#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
微信文件查看器高级版 - WeChat File Viewer Advanced
功能：批量处理、智能分类、时间线视图、重复文件检测、视频缩略图查找
版本: v2.1 (稳定性修复版)

优化内容：
1. 修复删除视频缩略图功能
2. 简化工具栏，移除冗余按钮
3. 添加缩略图右键菜单
4. 底部操作栏精简，使用右键菜单进行更多操作
5. 界面布局优化
"""

import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from pathlib import Path
from datetime import datetime, timedelta
import threading
import hashlib
import shutil
import re
import subprocess
from collections import defaultdict
import json
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Optional, Dict, List, Any, Callable, Tuple
import tempfile

# 常量定义
CONFIG_FILE = "wechat_viewer_config.json"
DEFAULT_BATCH_SIZE = 100
MAX_MD5_SIZE = 10 * 1024 * 1024  # 10MB - 超过此大小只计算部分MD5
MAX_WORKERS = 4  # 线程池最大工作线程数

# 预编译后缀序号正则（热路径优化，避免每次调用重新编译）
_SUFFIX_PATTERNS = [re.compile(p, re.IGNORECASE) for p in [
    r'[_\-]\d+$',           # file_1, file-2
    r'\s*\(\d+\)$',         # file(1), file (1)
    r'\s*\[\d+\]$',         # file[1]
    r'[_\-]copy\d*$',       # file_copy, file_copy2
    r'\s*-\s*副本\d*$',     # file - 副本, file - 副本2
    r'[_\-]备份\d*$',       # file_备份
    r'\s*副本\d*$',         # file副本
]]

try:
    from PIL import Image, ImageTk
    PIL_AVAILABLE = True
except ImportError:
    PIL_AVAILABLE = False
    print("警告: 未安装Pillow，图片预览功能将不可用")
    print("请运行: pip install Pillow")

# ffmpeg 可用性检查
FFMPEG_AVAILABLE = None  # None=未检测, True=可用, False=不可用

def check_ffmpeg():
    """检测ffmpeg是否可用"""
    global FFMPEG_AVAILABLE
    if FFMPEG_AVAILABLE is not None:
        return FFMPEG_AVAILABLE
    import shutil
    FFMPEG_AVAILABLE = shutil.which('ffmpeg') is not None
    if not FFMPEG_AVAILABLE:
        print("提示: 未找到ffmpeg，视频预览功能将不可用")
        print("请安装ffmpeg并确保在PATH中: https://ffmpeg.org/download.html")
    return FFMPEG_AVAILABLE

# 文件类型分类
FILE_CATEGORIES = {
    '图片': ['.jpg', '.jpeg', '.png', '.gif', '.bmp', '.webp', '.ico', '.tiff', '.tif', '.svg', '.heic', '.raw'],
    '视频': ['.mp4', '.avi', '.mov', '.mkv', '.flv', '.wmv', '.m4v', '.3gp', '.mpeg', '.mpg', '.ts', '.webm'],
    '文档': ['.pdf', '.doc', '.docx', '.xls', '.xlsx', '.ppt', '.pptx', '.txt', '.csv', '.rtf', '.md', '.html', '.xml', '.json'],
    '音频': ['.mp3', '.wav', '.wma', '.aac', '.m4a', '.ogg', '.flac', '.opus', '.m4p'],
    '压缩包': ['.zip', '.rar', '.7z', '.tar', '.gz', '.bz2', '.xz', '.tar.gz', '.tar.bz2', '.tar.xz'],
    '数据库': ['.db', '.dat', '.sqlite', '.sqlite3', '.idx', '.db-journal'],
    '可执行文件': ['.exe', '.dll', '.msi', '.bat', '.cmd', '.sh', '.py', '.jar', '.app'],
    '其他': []
}

# 图片和视频扩展名集合（用于名称分组功能）
IMAGE_EXTS = set(FILE_CATEGORIES['图片'])
VIDEO_EXTS = set(FILE_CATEGORIES['视频'])

# 临时文件模式
TEMP_PATTERNS = ['temp', 'cache', 'tmp', '.tmp', 'Temp', 'Cache', 'TMP']

# 进度更新节流间隔（秒），控制持久化 PS 会话中进度回调的频率
_PS_PROGRESS_INTERVAL = 0.3


class _PSPowerShellSession:
    """持久化 PowerShell 子进程，用于批量删除文件到回收站。

    通过 stdin/stdout 管道与单个 PowerShell 进程通信，
    整个批量删除过程中仅启动一次 PowerShell，避免反复冷启动的开销。

    用法::

        with _PSPowerShellSession() as session:
            success, failed = session.delete_files(paths, progress_callback)
    """

    def __init__(self):
        self._proc: Optional[subprocess.Popen] = None

    def __enter__(self):
        self._proc = subprocess.Popen(
            ['powershell.exe', '-NoProfile', '-NonInteractive', '-Command', '-'],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,  # 改用文本模式
            encoding='gbk',  # Windows PowerShell 默认输出是 GBK
            bufsize=1,  # 行缓冲
        )
        # 预加载程序集
        try:
            self._proc.stdin.write('Add-Type -AssemblyName Microsoft.VisualBasic\n')
            self._proc.stdin.flush()
        except Exception:
            self._close()
            raise
        return self

    def _read_line(self):
        """从 stdout 读取一行"""
        try:
            line = self._proc.stdout.readline().strip()
            return line
        except Exception:
            return ''

    def delete_files(self, filepaths, progress_callback=None):
        """通过持久化 PowerShell 会话逐文件删除到回收站。"""
        if not self._proc or self._proc.poll() is not None:
            print("错误: PowerShell 进程未启动或已终止")
            return (0, len(filepaths), [], list(filepaths))

        total = len(filepaths)
        success_count = 0
        failed_count = 0
        deleted_files = []
        failed_files = []
        last_callback_time = time.time()

        print(f"PowerShell: 开始删除 {total} 个文件...")

        for i, filepath in enumerate(filepaths):
            # 先检查文件是否存在
            if not os.path.exists(filepath):
                print(f"文件不存在，跳过: {filepath}")
                failed_count += 1
                failed_files.append(filepath)
                continue

            # 保持原始 Windows 路径格式（带反斜杠）
            # 对于 PowerShell 字符串，只需转义单引号
            escaped = filepath.replace("'", "''")

            try:
                # 构建 PowerShell 命令
                cmd_str = (
                    f"$path = '{escaped}'; "
                    f"if (Test-Path $path) {{ "
                    f"  [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($path, 'OnlyErrorDialogs', 'SendToRecycleBin'); "
                    f"  Write-Host 'OK' "
                    f"}} else {{ "
                    f"  Write-Host 'FAIL: File not found' "
                    f"}}\n"
                )
                self._proc.stdin.write(cmd_str)
                self._proc.stdin.flush()

                # 读取对应的结果行
                result_line = self._read_line()
                if result_line == 'OK':
                    success_count += 1
                    deleted_files.append(filepath)
                else:
                    failed_count += 1
                    failed_files.append(filepath)
                    print(f"删除失败: {filepath}, 输出: {result_line}")
            except Exception as e:
                failed_count += 1
                failed_files.append(filepath)
                print(f"删除异常: {filepath}, 错误: {e}")

            # 节流进度回调
            now = time.time()
            if progress_callback and (now - last_callback_time >= _PS_PROGRESS_INTERVAL or i == total - 1):
                progress_callback(i + 1, total)
                last_callback_time = now

        print(f"PowerShell: 删除完成，成功 {success_count}, 失败 {failed_count}")
        return (success_count, failed_count, deleted_files, failed_files)

    def _close(self):
        """安全关闭 PowerShell 进程。"""
        if self._proc is None:
            return
        try:
            if self._proc.stdin and not self._proc.stdin.closed:
                self._proc.stdin.write('exit\n')
                self._proc.stdin.flush()
            self._proc.wait(timeout=5)
        except Exception:
            try:
                self._proc.terminate()
            except Exception:
                pass
        finally:
            self._proc = None

    def __exit__(self, *args):
        self._close()


class ConfigManager:
    """配置管理器 - 管理应用配置"""

    def __init__(self, config_file: str = CONFIG_FILE):
        self.config_file = config_file
        self.config = self.load_config()

    def load_config(self) -> dict:
        """加载配置"""
        if os.path.exists(self.config_file):
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception as e:
                print(f"加载配置失败: {e}")
        return self.get_default_config()

    def save_config(self):
        """保存配置"""
        try:
            with open(self.config_file, 'w', encoding='utf-8') as f:
                json.dump(self.config, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存配置失败: {e}")

    def get_default_config(self) -> dict:
        """获取默认配置"""
        return {
            'last_folder': '',
            'thumbnail_path': self.detect_wechat_video_path(),
            'window_size': {'width': 1600, 'height': 1000},
            'batch_size': DEFAULT_BATCH_SIZE,
            'auto_scan': False,
            'show_hidden_files': False
        }

    def detect_wechat_video_path(self) -> str:
        """自动检测微信视频缩略图路径（仅使用通用路径，不含硬编码个人路径）"""
        common_paths = [
            os.path.expandvars(r"%USERPROFILE%\Documents\WeChat Files"),
            os.path.expandvars(r"%USERPROFILE%\Documents\微信文件"),
            os.path.expandvars(r"%USERPROFILE%\Documents\WeChat"),
        ]

        for base_path in common_paths:
            if not os.path.exists(base_path):
                continue
            # 查找包含 msg/video 的子目录
            for root, dirs, files in os.walk(base_path):
                if 'video' in root.lower() and 'msg' in root.lower():
                    return root
                for d in dirs:
                    if d.lower() == 'video':
                        video_path = os.path.join(root, d)
                        if os.path.exists(video_path):
                            return video_path
        return ''

    def get(self, key: str, default=None):
        """获取配置项"""
        return self.config.get(key, default)

    def set(self, key: str, value):
        """设置配置项"""
        self.config[key] = value
        self.save_config()

class WeChatFileViewerAdvanced:
    def __init__(self, root):
        self.root = root
        self.root.title("微信文件查看器高级版 - WeChat File Viewer Advanced v2.1")
        self.root.geometry("1600x1000")
        self.root.minsize(1200, 800)

        # 配置管理
        self.config = ConfigManager()

        # 数据存储
        self.all_files: List[Dict[str, Any]] = []
        self.filtered_files: List[Dict[str, Any]] = []
        self.duplicate_groups: Dict[int, List[Dict]] = {}
        self.thumbnail_files: List[Dict[str, Any]] = []
        self.current_view = 'list'
        self.selected_items = set()
        self.scan_cancelled = False
        self.descending_var = tk.BooleanVar(value=True)

        # 线程锁保护共享数据
        self.data_lock = threading.Lock()

        # 线程池管理 - 全局复用，避免重复创建
        self.executor = ThreadPoolExecutor(max_workers=MAX_WORKERS)

        # 图片预览缓存
        self.preview_cache: Dict[str, Any] = {}
        self.max_cache_size = 50
        self.preview_cache_lock = threading.Lock()

        # 实时搜索防抖 timer
        self._search_after_id = None

        # 临时文件清理
        self.temp_files: List[str] = []
        self.is_closing = False

        # 创建界面
        self.create_menu()
        self.create_toolbar()
        self.create_main_layout()
        self.create_status_bar()

        # 窗口关闭时优雅清理（替代 __del__）
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

        # 加载上次的路径
        last_folder = self.config.get('last_folder', '')
        if last_folder and os.path.exists(last_folder):
            self.folder_path.set(last_folder)

    def on_close(self):
        """窗口关闭时清理资源（替代 __del__，保证调用时机确定）"""
        self.is_closing = True
        try:
            self.cleanup_temp_files()
            self.executor.shutdown(wait=False)
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass

    def safe_after(self, delay_ms: int, callback: Callable):
        """在窗口关闭后阻止新的 Tk 回调，减少退出阶段异常。"""
        if self.is_closing:
            return None
        try:
            return self.root.after(delay_ms, callback)
        except tk.TclError:
            return None

    def _cache_preview(self, cache_key: str, photo):
        """线程安全地维护预览缓存。"""
        with self.preview_cache_lock:
            if len(self.preview_cache) >= self.max_cache_size:
                oldest_key = next(iter(self.preview_cache))
                del self.preview_cache[oldest_key]
            self.preview_cache[cache_key] = photo

    def _get_cached_preview(self, cache_key: str):
        with self.preview_cache_lock:
            return self.preview_cache.get(cache_key)

    def create_menu(self):
        """创建菜单栏"""
        menubar = tk.Menu(self.root)
        self.root.config(menu=menubar)

        # 文件菜单
        file_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="文件", menu=file_menu)
        file_menu.add_command(label="选择文件夹", command=self.select_folder, accelerator="Ctrl+O")
        file_menu.add_command(label="重新扫描", command=self.scan_files, accelerator="F5")
        file_menu.add_separator()
        file_menu.add_command(label="导出选中文件...", command=self.export_selected)
        file_menu.add_command(label="批量重命名...", command=self.batch_rename)
        file_menu.add_separator()
        file_menu.add_command(label="退出", command=self.on_close, accelerator="Alt+F4")

        # 视图菜单
        view_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="视图", menu=view_menu)
        view_menu.add_command(label="列表视图", command=lambda: self.switch_view('list'))
        view_menu.add_command(label="时间线视图", command=lambda: self.switch_view('timeline'))
        view_menu.add_command(label="重复文件视图", command=lambda: self.switch_view('duplicates'))
        view_menu.add_command(label="视频缩略图视图", command=lambda: self.switch_view('thumbnails'))
        view_menu.add_separator()
        view_menu.add_command(label="显示统计图表", command=self.show_statistics)

        # 工具菜单
        tools_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="工具", menu=tools_menu)
        tools_menu.add_command(label="清理临时文件", command=self.clean_temp_files)
        tools_menu.add_command(label="查找重复文件", command=self.find_duplicates)
        tools_menu.add_command(label="按日期整理文件", command=self.organize_by_date)
        tools_menu.add_command(label="查找视频缩略图", command=self.find_video_thumbnails)
        tools_menu.add_command(label="生成完整报告", command=self.generate_full_report)
        tools_menu.add_separator()
        tools_menu.add_command(label="设置...", command=self.show_settings)

        # 帮助菜单
        help_menu = tk.Menu(menubar, tearoff=0)
        menubar.add_cascade(label="帮助", menu=help_menu)
        help_menu.add_command(label="使用说明", command=self.show_help)
        help_menu.add_command(label="关于", command=self.show_about)

        # 绑定快捷键
        self.root.bind('<Control-o>', lambda e: self.select_folder())
        self.root.bind('<F5>', lambda e: self.scan_files())
        self.root.bind('<Delete>', lambda e: self.delete_selected())
        self.root.bind('<Control-a>', lambda e: self.select_all())

    def create_toolbar(self):
        """创建工具栏"""
        toolbar = ttk.Frame(self.root, padding="5")
        toolbar.pack(fill=tk.X, padx=5, pady=2)

        # 路径选择
        ttk.Label(toolbar, text="📁").pack(side=tk.LEFT, padx=2)
        self.folder_path = tk.StringVar()
        folder_entry = ttk.Entry(toolbar, textvariable=self.folder_path, width=50)
        folder_entry.pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="浏览", command=self.select_folder, width=8).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="扫描", command=self.scan_files, width=8).pack(side=tk.LEFT, padx=2)
        self.cancel_btn = ttk.Button(toolbar, text="⏹ 取消", command=self.cancel_scan, width=8, state=tk.DISABLED)
        self.cancel_btn.pack(side=tk.LEFT, padx=2)

        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)

        # 视图切换
        ttk.Label(toolbar, text="视图:").pack(side=tk.LEFT, padx=2)
        self.view_var = tk.StringVar(value='list')
        ttk.Radiobutton(toolbar, text="列表", variable=self.view_var, value='list',
                       command=lambda: self.switch_view('list')).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="时间线", variable=self.view_var, value='timeline',
                       command=lambda: self.switch_view('timeline')).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="重复文件", variable=self.view_var, value='duplicates',
                       command=lambda: self.switch_view('duplicates')).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="缩略图", variable=self.view_var, value='thumbnails',
                       command=lambda: self.switch_view('thumbnails')).pack(side=tk.LEFT)

        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)

        # 快速操作
        ttk.Button(toolbar, text="📊 统计", command=self.show_statistics, width=10).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="🔍 重复文件", command=self.find_duplicates, width=12).pack(side=tk.LEFT, padx=2)

    def create_main_layout(self):
        """创建主界面布局"""
        # 主分割面板
        paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 左侧控制面板
        left_frame = ttk.Frame(paned, padding="5", width=280)
        left_frame.pack_propagate(False)
        paned.add(left_frame, weight=0)

        # 搜索框
        search_frame = ttk.LabelFrame(left_frame, text="🔍 搜索", padding="5")
        search_frame.pack(fill=tk.X, pady=5)
        self.search_var = tk.StringVar()
        search_entry = ttk.Entry(search_frame, textvariable=self.search_var)
        search_entry.pack(fill=tk.X, padx=5, pady=5)
        search_entry.bind('<Return>', lambda e: self.apply_filters())
        # 实时搜索防抖（300ms）
        self.search_var.trace_add('write', self._on_search_changed)

        search_btn_frame = ttk.Frame(search_frame)
        search_btn_frame.pack(fill=tk.X, padx=5)
        ttk.Button(search_btn_frame, text="搜索", command=self.apply_filters, width=10).pack(side=tk.LEFT, padx=2)
        ttk.Button(search_btn_frame, text="清除", command=self.clear_filters, width=10).pack(side=tk.LEFT, padx=2)

        # 文件类型筛选
        type_frame = ttk.LabelFrame(left_frame, text="📂 文件类型", padding="5")
        type_frame.pack(fill=tk.X, pady=5)

        self.type_vars = {}
        type_btn_frame = ttk.Frame(type_frame)
        type_btn_frame.pack(fill=tk.X, padx=5, pady=2)
        ttk.Button(type_btn_frame, text="全选", command=self.select_all_types, width=8).pack(side=tk.LEFT, padx=2)
        ttk.Button(type_btn_frame, text="全不选", command=self.deselect_all_types, width=8).pack(side=tk.LEFT, padx=2)

        type_container = ttk.Frame(type_frame)
        type_container.pack(fill=tk.X, padx=5)

        for i, file_type in enumerate(FILE_CATEGORIES.keys()):
            var = tk.BooleanVar(value=True)
            self.type_vars[file_type] = var
            ttk.Checkbutton(type_container, text=file_type, variable=var,
                          command=self.apply_filters).pack(anchor=tk.W)

        # 日期筛选
        date_frame = ttk.LabelFrame(left_frame, text="📅 日期范围", padding="5")
        date_frame.pack(fill=tk.X, pady=5)

        ttk.Label(date_frame, text="开始:").pack(anchor=tk.W, padx=5)
        self.start_date = ttk.Entry(date_frame)
        self.start_date.pack(fill=tk.X, padx=5, pady=2)
        self.start_date.insert(0, "2020-01-01")

        ttk.Label(date_frame, text="结束:").pack(anchor=tk.W, padx=5)
        self.end_date = ttk.Entry(date_frame)
        self.end_date.pack(fill=tk.X, padx=5, pady=2)
        self.end_date.insert(0, datetime.now().strftime("%Y-%m-%d"))

        ttk.Button(date_frame, text="应用筛选", command=self.apply_filters).pack(fill=tk.X, padx=5, pady=5)

        # 大小筛选
        size_frame = ttk.LabelFrame(left_frame, text="📏 文件大小", padding="5")
        size_frame.pack(fill=tk.X, pady=5)

        ttk.Label(size_frame, text="最小 (MB):").pack(anchor=tk.W, padx=5)
        self.min_size = ttk.Entry(size_frame)
        self.min_size.pack(fill=tk.X, padx=5, pady=2)
        self.min_size.insert(0, "0")

        ttk.Label(size_frame, text="最大 (MB):").pack(anchor=tk.W, padx=5)
        self.max_size = ttk.Entry(size_frame)
        self.max_size.pack(fill=tk.X, padx=5, pady=2)
        self.max_size.insert(0, "10000")

        # 统计信息
        self.stats_frame = ttk.LabelFrame(left_frame, text="📈 统计信息", padding="5")
        self.stats_frame.pack(fill=tk.X, pady=5)

        self.stats_text = tk.Text(self.stats_frame, height=10, wrap=tk.WORD, state=tk.DISABLED)
        self.stats_text.pack(fill=tk.BOTH, expand=True, padx=5, pady=5)

        # 右侧内容区
        right_frame = ttk.Frame(paned, padding="5")
        paned.add(right_frame, weight=1)

        # 创建Notebook用于多视图
        self.notebook = ttk.Notebook(right_frame)
        self.notebook.pack(fill=tk.BOTH, expand=True)

        # 列表视图
        self.list_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.list_frame, text="文件列表")
        self.create_list_view()

        # 时间线视图
        self.timeline_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.timeline_frame, text="时间线")
        self.create_timeline_view()

        # 重复文件视图
        self.duplicates_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.duplicates_frame, text="重复文件")
        self.create_duplicates_view()

        # 视频缩略图视图
        self.thumbnails_frame = ttk.Frame(self.notebook)
        self.notebook.add(self.thumbnails_frame, text="视频缩略图")
        self.create_thumbnails_view()

        # 预览区
        preview_container = ttk.LabelFrame(right_frame, text="👁️ 预览", padding="5", height=200)
        preview_container.pack(fill=tk.X, pady=5)
        preview_container.pack_propagate(False)

        self.preview_label = ttk.Label(preview_container, text="选择文件以预览",
                                      justify=tk.CENTER, wraplength=500)
        self.preview_label.pack(expand=True)

        # 底部操作栏
        btn_frame = ttk.Frame(right_frame)
        btn_frame.pack(fill=tk.X, pady=5)

        ttk.Button(btn_frame, text="📂 打开位置", command=self.open_file_location).pack(side=tk.LEFT, padx=5)
        ttk.Button(btn_frame, text="▶️ 打开文件", command=self.open_file).pack(side=tk.LEFT, padx=5)
        ttk.Label(btn_frame, text="（右键列表可进行更多操作）").pack(side=tk.LEFT, padx=20)

    def create_list_view(self):
        """创建列表视图"""
        # 工具栏
        toolbar = ttk.Frame(self.list_frame)
        toolbar.pack(fill=tk.X, pady=2)

        ttk.Label(toolbar, text="排序:").pack(side=tk.LEFT, padx=5)
        self.sort_var = tk.StringVar(value='mtime')
        ttk.Radiobutton(toolbar, text="日期", variable=self.sort_var, value='mtime',
                       command=self.apply_filters).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="名称", variable=self.sort_var, value='name',
                       command=self.apply_filters).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="大小", variable=self.sort_var, value='size',
                       command=self.apply_filters).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="类型", variable=self.sort_var, value='type',
                       command=self.apply_filters).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="📷名称分组", variable=self.sort_var, value='name_group',
                       command=self.apply_filters).pack(side=tk.LEFT)

        ttk.Checkbutton(toolbar, text="降序", variable=self.descending_var,
                       command=self.sort_only).pack(side=tk.LEFT, padx=10)

        ttk.Separator(toolbar, orient=tk.VERTICAL).pack(side=tk.LEFT, fill=tk.Y, padx=10)

        # 批量选择按钮
        ttk.Button(toolbar, text="☑️ 全选", command=self.select_all, width=8).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="🔲 反选", command=self.select_inverse, width=8).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="📋 按类型选", command=self.select_by_type_dialog, width=10).pack(side=tk.LEFT, padx=2)
        ttk.Button(toolbar, text="🗑️ 删除图片", command=self.delete_images_in_groups, width=10).pack(side=tk.LEFT, padx=2)

        # 文件列表
        list_container = ttk.Frame(self.list_frame)
        list_container.pack(fill=tk.BOTH, expand=True)

        columns = ('文件名', '类型', '大小', '修改日期', '路径')
        self.tree = ttk.Treeview(list_container, columns=columns, show='headings',
                                selectmode='extended')

        # 设置列
        for col in columns:
            self.tree.heading(col, text=col, command=lambda c=col: self.sort_by(c))
            if col == '路径':
                self.tree.column(col, width=400)
            elif col == '文件名':
                self.tree.column(col, width=250)
            else:
                self.tree.column(col, width=100)

        # 滚动条
        vsb = ttk.Scrollbar(list_container, orient="vertical", command=self.tree.yview)
        hsb = ttk.Scrollbar(list_container, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')

        list_container.grid_rowconfigure(0, weight=1)
        list_container.grid_columnconfigure(0, weight=1)

        # 绑定事件
        self.tree.bind('<Double-1>', self.on_item_double_click)
        self.tree.bind('<<TreeviewSelect>>', self.on_item_select)
        # 右键菜单
        self.tree.bind('<Button-3>', self.show_context_menu)
        self._create_context_menu()

    def _create_context_menu(self):
        """创建列表右键菜单"""
        self.context_menu = tk.Menu(self.root, tearoff=0)
        self.context_menu.add_command(label="▶️ 打开文件", command=self.open_file)
        self.context_menu.add_command(label="📂 打开所在位置", command=self.open_file_location)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="📤 导出选中", command=self.export_selected)
        self.context_menu.add_command(label="🗑️ 删除选中", command=self.delete_selected)
        self.context_menu.add_separator()
        self.context_menu.add_command(label="📋 复制路径", command=self.copy_path)

    def show_context_menu(self, event):
        """显示右键菜单"""
        item = self.tree.identify_row(event.y)
        if item:
            if item not in self.tree.selection():
                self.tree.selection_set(item)
            try:
                self.context_menu.tk_popup(event.x_root, event.y_root)
            finally:
                self.context_menu.grab_release()

    def create_timeline_view(self):
        """创建时间线视图"""
        # 时间线工具栏
        toolbar = ttk.Frame(self.timeline_frame)
        toolbar.pack(fill=tk.X, pady=2)

        ttk.Label(toolbar, text="分组:").pack(side=tk.LEFT, padx=5)
        self.timeline_group = tk.StringVar(value='month')
        ttk.Radiobutton(toolbar, text="按月", variable=self.timeline_group, value='month',
                       command=self.update_timeline).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="按年", variable=self.timeline_group, value='year',
                       command=self.update_timeline).pack(side=tk.LEFT)
        ttk.Radiobutton(toolbar, text="按天", variable=self.timeline_group, value='day',
                       command=self.update_timeline).pack(side=tk.LEFT)

        # 时间线树
        timeline_container = ttk.Frame(self.timeline_frame)
        timeline_container.pack(fill=tk.BOTH, expand=True)

        self.timeline_tree = ttk.Treeview(timeline_container, show='tree', selectmode='browse')
        vsb = ttk.Scrollbar(timeline_container, orient="vertical", command=self.timeline_tree.yview)
        self.timeline_tree.configure(yscrollcommand=vsb.set)

        self.timeline_tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')

        timeline_container.grid_rowconfigure(0, weight=1)
        timeline_container.grid_columnconfigure(0, weight=1)

        self.timeline_tree.bind('<Double-1>', self.on_timeline_double_click)

    def create_duplicates_view(self):
        """创建重复文件视图"""
        # 工具栏
        toolbar = ttk.Frame(self.duplicates_frame)
        toolbar.pack(fill=tk.X, pady=2)

        ttk.Button(toolbar, text="🔍 扫描重复文件", command=self.find_duplicates).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="🗑️ 一键删除建议项", command=self.delete_duplicate_selected).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="📤 导出重复列表", command=self.export_duplicate_list).pack(side=tk.LEFT, padx=5)

        # 重复文件列表
        dup_container = ttk.Frame(self.duplicates_frame)
        dup_container.pack(fill=tk.BOTH, expand=True)

        columns = ('组', '建议', '文件名', '大小', '修改日期', '路径')
        self.duplicates_tree = ttk.Treeview(dup_container, columns=columns, show='headings',
                                           selectmode='extended')

        for col in columns:
            self.duplicates_tree.heading(col, text=col)
            if col == '路径':
                self.duplicates_tree.column(col, width=350)
            elif col == '建议':
                self.duplicates_tree.column(col, width=100)
            elif col == '组':
                self.duplicates_tree.column(col, width=50)
            else:
                self.duplicates_tree.column(col, width=120)

        # 高亮标签样式
        self.duplicates_tree.tag_configure('keep', background='#d4edda')       # 浅绿 - 保留
        self.duplicates_tree.tag_configure('delete', background='#f8d7da')     # 浅红 - 建议删除

        vsb = ttk.Scrollbar(dup_container, orient="vertical", command=self.duplicates_tree.yview)
        hsb = ttk.Scrollbar(dup_container, orient="horizontal", command=self.duplicates_tree.xview)
        self.duplicates_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.duplicates_tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')

        dup_container.grid_rowconfigure(0, weight=1)
        dup_container.grid_columnconfigure(0, weight=1)

        # 绑定事件
        self.duplicates_tree.bind('<<TreeviewSelect>>', self.on_duplicate_select)
        self.duplicates_tree.bind('<Double-1>', self.on_duplicate_double_click)
        self.duplicates_tree.bind('<Button-3>', self.show_duplicates_context_menu)

    def show_duplicates_context_menu(self, event):
        """显示重复文件右键菜单"""
        item = self.duplicates_tree.identify_row(event.y)
        if item:
            if item not in self.duplicates_tree.selection():
                self.duplicates_tree.selection_set(item)
            menu = tk.Menu(self.root, tearoff=0)
            menu.add_command(label="▶️ 打开文件", command=self.on_duplicate_double_click)
            menu.add_command(label="📂 打开所在位置", command=self.open_duplicate_location)
            menu.add_separator()
            menu.add_command(label="📋 复制路径", command=self.copy_duplicate_path)
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

    def open_duplicate_location(self):
        """打开重复文件所在位置"""
        selection = self.duplicates_tree.selection()
        if selection:
            item = self.duplicates_tree.item(selection[0])
            filepath = item['values'][5]  # 路径在第6列
            folder = os.path.dirname(filepath)
            if os.path.exists(folder):
                os.startfile(folder)

    def copy_duplicate_path(self):
        """复制重复文件路径"""
        selection = self.duplicates_tree.selection()
        if selection:
            item = self.duplicates_tree.item(selection[0])
            filepath = item['values'][5]
            self.root.clipboard_clear()
            self.root.clipboard_append(filepath)
            self.update_status("路径已复制到剪贴板")

    def on_duplicate_select(self, event):
        """重复文件列表选中时更新预览"""
        selection = self.duplicates_tree.selection()
        if selection:
            item = self.duplicates_tree.item(selection[0])
            values = item.get('values') or ()
            if len(values) > 5:
                self.preview_file(values[5])

    def on_duplicate_double_click(self, event=None):
        """双击打开重复文件"""
        selection = self.duplicates_tree.selection()
        if selection:
            item = self.duplicates_tree.item(selection[0])
            filepath = item['values'][5]  # 路径在第6列
            self.open_file_path(filepath)

    def create_thumbnails_view(self):
        """创建视频缩略图视图"""
        # 工具栏
        toolbar = ttk.Frame(self.thumbnails_frame)
        toolbar.pack(fill=tk.X, pady=2)

        ttk.Button(toolbar, text="🔍 扫描缩略图", command=self.find_video_thumbnails).pack(side=tk.LEFT, padx=5)
        ttk.Label(toolbar, text="视频缩略图路径:").pack(side=tk.LEFT, padx=10)
        default_thumb_path = self.config.get('thumbnail_path', '')
        self.thumbnail_path_var = tk.StringVar(value=default_thumb_path)
        ttk.Entry(toolbar, textvariable=self.thumbnail_path_var, width=50).pack(side=tk.LEFT, padx=5)
        ttk.Button(toolbar, text="浏览...", command=lambda: self._browse_thumb_path(self.thumbnail_path_var)).pack(side=tk.LEFT, padx=5)

        # 缩略图列表
        thumb_container = ttk.Frame(self.thumbnails_frame)
        thumb_container.pack(fill=tk.BOTH, expand=True)

        columns = ('文件名', '日期文件夹', '大小', '修改日期', '路径')
        self.thumbnails_tree = ttk.Treeview(thumb_container, columns=columns, show='headings', selectmode='extended')

        for col in columns:
            self.thumbnails_tree.heading(col, text=col)
            if col == '路径':
                self.thumbnails_tree.column(col, width=400)
            elif col == '文件名':
                self.thumbnails_tree.column(col, width=250)
            elif col == '日期文件夹':
                self.thumbnails_tree.column(col, width=100)
            else:
                self.thumbnails_tree.column(col, width=120)

        # 滚动条
        vsb = ttk.Scrollbar(thumb_container, orient="vertical", command=self.thumbnails_tree.yview)
        hsb = ttk.Scrollbar(thumb_container, orient="horizontal", command=self.thumbnails_tree.xview)
        self.thumbnails_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)

        self.thumbnails_tree.grid(row=0, column=0, sticky='nsew')
        vsb.grid(row=0, column=1, sticky='ns')
        hsb.grid(row=1, column=0, sticky='ew')

        thumb_container.grid_rowconfigure(0, weight=1)
        thumb_container.grid_columnconfigure(0, weight=1)

        # 绑定事件
        self.thumbnails_tree.bind('<Double-1>', self.on_thumbnail_double_click)
        self.thumbnails_tree.bind('<<TreeviewSelect>>', self.on_thumbnail_select)
        # 右键菜单
        self.thumbnails_tree.bind('<Button-3>', self.show_thumbnail_context_menu)

    def show_thumbnail_context_menu(self, event):
        """显示缩略图右键菜单"""
        item = self.thumbnails_tree.identify_row(event.y)
        if item:
            if item not in self.thumbnails_tree.selection():
                self.thumbnails_tree.selection_set(item)
            menu = tk.Menu(self.root, tearoff=0)
            menu.add_command(label="▶️ 打开文件", command=self.on_thumbnail_double_click)
            menu.add_command(label="📂 打开所在位置", command=self.open_thumbnail_location)
            menu.add_separator()
            menu.add_command(label="📤 导出选中", command=self.export_selected_thumbnails)
            menu.add_command(label="🗑️ 删除选中", command=self.delete_selected_thumbnails)
            try:
                menu.tk_popup(event.x_root, event.y_root)
            finally:
                menu.grab_release()

    def open_thumbnail_location(self):
        """打开缩略图所在位置"""
        selection = self.thumbnails_tree.selection()
        if selection:
            item = self.thumbnails_tree.item(selection[0])
            filepath = item['values'][4]
            folder = os.path.dirname(filepath)
            if os.path.exists(folder):
                os.startfile(folder)

    def create_status_bar(self):
        """创建状态栏（进度条在上方，状态文字在最底部）"""
        self.progress = ttk.Progressbar(self.root, mode='determinate', length=200)
        self.progress.pack(side=tk.BOTTOM, fill=tk.X, padx=5, pady=2)
        self.progress['value'] = 0

        self.status_bar = ttk.Label(self.root, text="就绪", relief=tk.SUNKEN, anchor=tk.W)
        self.status_bar.pack(side=tk.BOTTOM, fill=tk.X)

    def update_status(self, message):
        """更新状态栏（线程安全：通过 after 调度到主线程）"""
        self.safe_after(0, lambda: self.status_bar.config(text=message))

    def update_progress(self, value, maximum=100):
        """更新进度条（线程安全版本，通过 after 调度到主线程）"""
        self.safe_after(0, lambda: self._do_update_progress(value, maximum))

    def _do_update_progress(self, value, maximum=100):
        """实际更新进度条（仅在主线程执行）"""
        self.progress['maximum'] = maximum
        self.progress['value'] = value

    def cancel_scan(self):
        """取消扫描"""
        self.scan_cancelled = True
        self.update_status("正在取消扫描...")
        self.cancel_btn.config(state=tk.DISABLED)

    def select_folder(self):
        """选择文件夹"""
        initial_dir = self.folder_path.get() or self.config.get('last_folder') or "."
        folder = filedialog.askdirectory(initialdir=initial_dir)
        if folder:
            self.folder_path.set(folder)
            self.config.set('last_folder', folder)

    def get_file_type(self, filepath):
        """获取文件类型"""
        ext = Path(filepath).suffix.lower()
        for file_type, extensions in FILE_CATEGORIES.items():
            if ext in extensions:
                return file_type
        return '其他'

    def format_size(self, size):
        """格式化文件大小"""
        for unit in ['B', 'KB', 'MB', 'GB', 'TB']:
            if size < 1024:
                return f"{size:.2f} {unit}"
            size /= 1024
        return f"{size:.2f} PB"

    def scan_files(self):
        """扫描文件 - 优化版（单次遍历）"""
        folder = self.folder_path.get()
        if not folder or not os.path.exists(folder):
            messagebox.showerror("错误", "请选择有效的文件夹")
            return

        self.scan_cancelled = False
        self.update_status("正在扫描文件...")
        self.update_progress(0)
        self.all_files = []
        self.cancel_btn.config(state=tk.NORMAL)

        def scan():
            try:
                # 使用单次遍历收集所有文件路径
                file_list = []
                skip_dirs = {'.git', '__pycache__', 'node_modules', '.svn', '.hg'}
                show_hidden = self.config.get('show_hidden_files', False)

                for root_dir, dirs, files in os.walk(folder, followlinks=False):
                    if self.scan_cancelled:
                        break

                    # 过滤隐藏文件和系统目录
                    if not show_hidden:
                        dirs[:] = [d for d in dirs if not d.startswith('.')]
                    dirs[:] = [d for d in dirs if d not in skip_dirs]

                    for filename in files:
                        if self.scan_cancelled:
                            break
                        filepath = os.path.join(root_dir, filename)
                        file_list.append(filepath)

                total_files = len(file_list)
                processed = 0
                last_update = time.time()
                batch = []
                batch_size = 100  # 批量处理

                for filepath in file_list:
                    if self.scan_cancelled:
                        break

                    try:
                        stat = os.stat(filepath)
                        filename = os.path.basename(filepath)
                        file_info = {
                            'path': filepath,
                            'name': filename,
                            'size': stat.st_size,
                            'mtime': stat.st_mtime,
                            'type': self.get_file_type(filepath)
                        }
                        batch.append(file_info)

                        # 批量添加以减少锁竞争
                        if len(batch) >= batch_size:
                            with self.data_lock:
                                self.all_files.extend(batch)
                            batch = []

                    except (OSError, PermissionError) as e:
                        # 静默跳过无法访问的文件
                        continue
                    except Exception as e:
                        print(f"处理文件时出错: {filepath} - {e}")
                        continue

                    processed += 1
                    current_time = time.time()
                    # 限制更新频率，每0.3秒更新一次
                    if current_time - last_update > 0.3:
                        progress = (processed / total_files) * 100 if total_files > 0 else 0
                        self.safe_after(0, lambda p=progress: self.update_progress(p))
                        self.safe_after(0, lambda p=processed, t=total_files:
                                        self.update_status(f"已扫描 {p:,} / {t:,} 个文件..."))
                        last_update = current_time

                # 添加剩余的文件
                if batch:
                    with self.data_lock:
                        self.all_files.extend(batch)

                if not self.scan_cancelled:
                    self.safe_after(0, self.on_scan_complete)
            except Exception as e:
                self.safe_after(0, lambda: messagebox.showerror("错误", f"扫描失败: {str(e)}"))

        threading.Thread(target=scan, daemon=True).start()

    def on_scan_complete(self):
        """扫描完成回调"""
        self.update_progress(100)
        self.cancel_btn.config(state=tk.DISABLED)
        if self.scan_cancelled:
            self.update_status(f"扫描已取消，共找到 {len(self.all_files)} 个文件")
        else:
            self.update_status(f"扫描完成，共找到 {len(self.all_files)} 个文件")
        self.update_stats()
        self.apply_filters()
        self.update_timeline()

    def update_stats(self):
        """更新统计信息"""
        if not self.all_files:
            self.stats_text.config(state=tk.NORMAL)
            self.stats_text.delete(1.0, tk.END)
            self.stats_text.insert(tk.END, "未扫描")
            self.stats_text.config(state=tk.DISABLED)
            return

        total_size = sum(f['size'] for f in self.all_files)
        type_counts = defaultdict(lambda: {'count': 0, 'size': 0})
        for f in self.all_files:
            t = f['type']
            type_counts[t]['count'] += 1
            type_counts[t]['size'] += f['size']

        stats_str = f"总文件数: {len(self.all_files):,}\n"
        stats_str += f"总大小: {self.format_size(total_size)}\n\n"
        stats_str += "按类型:\n"
        for file_type, stats in sorted(type_counts.items(), key=lambda x: -x[1]['size']):
            stats_str += f"  {file_type}: {stats['count']:,} ({self.format_size(stats['size'])})\n"

        self.stats_text.config(state=tk.NORMAL)
        self.stats_text.delete(1.0, tk.END)
        self.stats_text.insert(tk.END, stats_str)
        self.stats_text.config(state=tk.DISABLED)

    def apply_filters(self):
        """应用筛选条件"""
        if not self.all_files:
            return

        self.update_status("正在筛选...")

        search_term = self.search_var.get().lower()
        selected_types = [t for t, v in self.type_vars.items() if v.get()]

        # 解析日期：结束日期加1天，确保当天所有文件都被包含
        try:
            start_date = datetime.strptime(self.start_date.get(), "%Y-%m-%d")
            end_date = datetime.strptime(self.end_date.get(), "%Y-%m-%d") + timedelta(days=1)
            start_timestamp = start_date.timestamp()
            end_timestamp = end_date.timestamp()
        except ValueError:
            start_timestamp = 0
            end_timestamp = float('inf')

        # 解析大小
        try:
            min_size_mb = float(self.min_size.get())
            max_size_mb = float(self.max_size.get())
            min_size = min_size_mb * 1024 * 1024
            max_size = max_size_mb * 1024 * 1024
        except ValueError:
            min_size = 0
            max_size = float('inf')

        # 筛选
        self.filtered_files = []
        for f in self.all_files:
            # 类型筛选
            if f['type'] not in selected_types:
                continue

            # 日期筛选（使用半开区间 [start, end+1day)）
            if not (start_timestamp <= f['mtime'] < end_timestamp):
                continue

            # 大小筛选
            if not (min_size <= f['size'] <= max_size):
                continue

            # 搜索词筛选
            if search_term and search_term not in f['name'].lower():
                continue

            self.filtered_files.append(f)

        # 排序
        self.sort_only()

        self.update_status(f"显示 {len(self.filtered_files):,} / {len(self.all_files):,} 个文件")

    def _on_search_changed(self, *args):
        """搜索内容变化时防抖触发（300ms 延迟，减少频繁筛选）"""
        if self._search_after_id is not None:
            self.root.after_cancel(self._search_after_id)
        self._search_after_id = self.root.after(300, self.apply_filters)

    def update_file_list(self, batch_size=500):
        """更新文件列表显示，分批渲染避免卡顿"""
        # 清空现有项目（一次调用 delete 所有子项，比逐个删除快得多）
        children = self.tree.get_children()
        if children:
            self.tree.delete(*children)

        if not self.filtered_files:
            return

        total = len(self.filtered_files)

        # 如果文件数量较少，直接全部插入
        if total <= batch_size:
            for f in self.filtered_files:
                mtime_str = datetime.fromtimestamp(f['mtime']).strftime('%Y-%m-%d %H:%M:%S')
                self.tree.insert('', tk.END, values=(
                    f['name'], f['type'], self.format_size(f['size']), mtime_str, f['path']
                ))
        else:
            # 大量文件时分批插入
            self._insert_batch(0, batch_size, total)

    def _insert_batch(self, start, batch_size, total):
        """分批插入文件到列表"""
        end = min(start + batch_size, total)

        for i in range(start, end):
            f = self.filtered_files[i]
            mtime_str = datetime.fromtimestamp(f['mtime']).strftime('%Y-%m-%d %H:%M:%S')
            size_str = self.format_size(f['size'])
            self.tree.insert('', tk.END, values=(
                f['name'],
                f['type'],
                size_str,
                mtime_str,
                f['path']
            ))

        # 更新状态
        self.update_status(f"正在加载... {end}/{total}")

        # 如果还有更多，继续下一批
        if end < total:
            self.root.after(10, lambda: self._insert_batch(end, batch_size, total))
        else:
            self.update_status(f"显示 {len(self.filtered_files):,} / {len(self.all_files):,} 个文件")

    def update_timeline(self):
        """更新时间线视图"""
        # 清空
        children = self.timeline_tree.get_children()
        if children:
            self.timeline_tree.delete(*children)

        if not self.filtered_files:
            return

        # 按时间分组
        group_format = {
            'year': '%Y年',
            'month': '%Y年%m月',
            'day': '%Y年%m月%d日'
        }[self.timeline_group.get()]

        groups = defaultdict(list)
        for f in self.filtered_files:
            date_key = datetime.fromtimestamp(f['mtime']).strftime(group_format)
            groups[date_key].append(f)

        # 添加到树
        for date_key in sorted(groups.keys(), reverse=True):
            files = groups[date_key]
            total_size = sum(f['size'] for f in files)
            node_text = f"{date_key} ({len(files)}个文件, {self.format_size(total_size)})"
            parent = self.timeline_tree.insert('', tk.END, text=node_text, open=False)

            for f in sorted(files, key=lambda x: x['mtime'], reverse=True):
                self.timeline_tree.insert(parent, tk.END,
                                        text=f"{f['name']} ({self.format_size(f['size'])})",
                                        values=(f['path'],))

    def switch_view(self, view_name):
        """切换视图"""
        self.current_view = view_name
        self.view_var.set(view_name)

        if view_name == 'list':
            self.notebook.select(self.list_frame)
        elif view_name == 'timeline':
            self.notebook.select(self.timeline_frame)
            self.update_timeline()
        elif view_name == 'duplicates':
            self.notebook.select(self.duplicates_frame)
        elif view_name == 'thumbnails':
            self.notebook.select(self.thumbnails_frame)

    def sort_only(self):
        """仅排序已筛选结果，不重新筛选"""
        if not self.filtered_files:
            return
        
        sort_key = self.sort_var.get()
        reverse = self.descending_var.get()
        
        if sort_key == 'name_group':
            # 名称分组排序：相同基础名称（无扩展名）的文件放在一起
            self.filtered_files = self._group_by_base_name(self.filtered_files, reverse)
        else:
            # 名称默认升序，其他默认降序
            if sort_key == 'name':
                reverse = not reverse
            self.filtered_files.sort(key=lambda x: x[sort_key], reverse=reverse)
        
        self.update_file_list()

    def _group_by_base_name(self, files, reverse=False):
        """将相同基础名称（无扩展名）的文件分组排序
        
        同一组的文件按：视频在前、图片在后排序
        组之间按基础名称排序
        """
        # 提取基础名称
        def get_base_name(f):
            name = f['name']
            # 去掉扩展名
            base = os.path.splitext(name)[0]
            # 可选：进一步去掉常见后缀如 _thumb, _副本 等
            for suffix_pattern in _SUFFIX_PATTERNS:
                base = suffix_pattern.sub('', base)
            return base.strip().lower()
        
        def get_ext_key(f):
            """返回排序键：图片返回1，视频返回0，其他返回2"""
            ext = os.path.splitext(f['name'])[1].lower()
            if ext in VIDEO_EXTS:
                return 0  # 视频优先
            elif ext in IMAGE_EXTS:
                return 1  # 图片其次
            else:
                return 2  # 其他最后
        
        # 按基础名称分组
        groups = defaultdict(list)
        for f in files:
            base = get_base_name(f)
            groups[base].append(f)
        
        # 对每个组内的文件排序：视频在前，图片在后
        for base in groups:
            groups[base].sort(key=lambda x: (get_ext_key(x), x.get('mtime', 0)), reverse=reverse)
        
        # 按基础名称排序后合并
        sorted_files = []
        for base in sorted(groups.keys(), reverse=reverse):
            sorted_files.extend(groups[base])
        
        return sorted_files

    def sort_by(self, col):
        """按列头排序：点击同一列切换升降序，点击新列使用默认方向"""
        sort_map = {'文件名': 'name', '类型': 'type', '大小': 'size', '修改日期': 'mtime'}
        if col not in sort_map:
            return
        key = sort_map[col]
        if self.sort_var.get() == key:
            # 同一列：切换升降序
            self.descending_var.set(not self.descending_var.get())
        else:
            # 新列：名称默认升序，其余默认降序
            self.sort_var.set(key)
            self.descending_var.set(key != 'name')
        self.sort_only()

    def on_item_select(self, event):
        """选中项改变时的处理"""
        selection = self.tree.selection()
        if selection:
            item = self.tree.item(selection[0])
            filepath = item['values'][4]
            self.preview_file(filepath)

    def on_item_double_click(self, event):
        """双击打开文件"""
        selection = self.tree.selection()
        if selection:
            item = self.tree.item(selection[0])
            filepath = item['values'][4]
            self.open_file_path(filepath)

    def on_timeline_double_click(self, event):
        """时间线双击"""
        selection = self.timeline_tree.selection()
        if selection:
            item = self.timeline_tree.item(selection[0])
            values = item.get('values', ())
            if values:
                filepath = values[0]
                self.open_file_path(filepath)

    def preview_file(self, filepath):
        """预览文件"""
        if not os.path.exists(filepath):
            self.preview_label.config(text="文件不存在", image="")
            return

        file_type = self.get_file_type(filepath)

        if file_type == '图片' and PIL_AVAILABLE:
            self.show_image_preview(filepath)
        elif file_type == '视频':
            self.show_video_preview(filepath)
        else:
            size = self.format_size(os.path.getsize(filepath))
            mtime = datetime.fromtimestamp(os.path.getmtime(filepath)).strftime('%Y-%m-%d %H:%M:%S')
            self.preview_label.config(text=f"文件名: {os.path.basename(filepath)}\n"
                                         f"类型: {file_type}\n"
                                         f"大小: {size}\n"
                                         f"修改时间: {mtime}",
                                     image="")

    def show_image_preview(self, filepath: str):
        """显示图片预览 - 优化版（带缓存）"""
        if not PIL_AVAILABLE:
            self.preview_label.config(text="Pillow未安装，无法预览图片", image="")
            return

        # 检查缓存
        cache_key = f"{filepath}_{os.path.getmtime(filepath)}"
        photo = self._get_cached_preview(cache_key)
        if photo is not None:
            self.preview_label.config(image=photo, text="")
            self.preview_label.image = photo
            return

        try:
            # 检查文件大小
            file_size = os.path.getsize(filepath)
            if file_size > 50 * 1024 * 1024:  # 大于50MB的图片
                self.preview_label.config(text=f"[图片文件过大]\n{os.path.basename(filepath)}\n{self.format_size(file_size)}\n\n双击打开查看",
                                         image="")
                return

            img = Image.open(filepath)
            # 调整大小以适应预览区域
            img.thumbnail((500, 180), Image.Resampling.LANCZOS)
            photo = ImageTk.PhotoImage(img)

            self._cache_preview(cache_key, photo)

            self.preview_label.config(image=photo, text="")
            self.preview_label.image = photo  # 保持引用
        except Exception as e:
            self.preview_label.config(text=f"无法预览图片: {str(e)}", image="")

    def show_video_preview(self, filepath: str):
        """显示视频预览 - 用ffmpeg提取第一帧"""
        if not check_ffmpeg():
            size = self.format_size(os.path.getsize(filepath))
            self.preview_label.config(text=f"[视频文件]\n{os.path.basename(filepath)}\n大小: {size}\n\n请安装ffmpeg以显示预览",
                                     image="")
            return

        # 检查缓存
        cache_key = f"video_{filepath}_{os.path.getmtime(filepath)}"
        photo = self._get_cached_preview(cache_key)
        if photo is not None:
            self.preview_label.config(image=photo, text="")
            self.preview_label.image = photo
            return

        # 文件大小限制
        file_size = os.path.getsize(filepath)
        if file_size > 100 * 1024 * 1024:
            self.preview_label.config(text=f"[视频文件过大]\n{os.path.basename(filepath)}\n{self.format_size(file_size)}\n\n双击打开查看",
                                     image="")
            return

        # 在后台线程中提取帧，避免UI卡顿
        import subprocess
        import threading
        import io

        def extract_frame():
            try:
                cmd = [
                    'ffmpeg', '-y',
                    '-i', filepath,
                    '-vf', 'select=eq(n\\,0)',
                    '-frames:v', '1',
                    '-f', 'image2pipe',
                    '-vcodec', 'png',
                    '-'
                ]
                proc = subprocess.run(cmd, capture_output=True, timeout=30)
                if proc.returncode != 0:
                    self.safe_after(0, lambda: self.preview_label.config(
                        text=f"[视频文件]\n{os.path.basename(filepath)}\n{self.format_size(file_size)}\n\n双击打开查看", image=""))
                    return

                img = Image.open(io.BytesIO(proc.stdout))
                img.thumbnail((500, 180), Image.Resampling.LANCZOS)

                def update_ui():
                    if self.is_closing:
                        return
                    photo = ImageTk.PhotoImage(img)
                    self._cache_preview(cache_key, photo)
                    self.preview_label.config(image=photo, text="")
                    self.preview_label.image = photo
                self.safe_after(0, update_ui)
            except Exception as e:
                def update_ui():
                    self.preview_label.config(text=f"[视频文件]\n{os.path.basename(filepath)}\n\n双击打开查看", image="")
                self.safe_after(0, update_ui)

        threading.Thread(target=extract_frame, daemon=True).start()

    def open_file_location(self):
        """打开文件所在位置"""
        selection = self.tree.selection()
        if selection:
            item = self.tree.item(selection[0])
            filepath = item['values'][4]
            folder = os.path.dirname(filepath)
            if os.path.exists(folder):
                os.startfile(folder)

    def open_file(self):
        """打开选中的文件"""
        selection = self.tree.selection()
        if selection:
            item = self.tree.item(selection[0])
            filepath = item['values'][4]
            self.open_file_path(filepath)

    def open_file_path(self, filepath):
        """打开指定文件"""
        if os.path.exists(filepath):
            try:
                os.startfile(filepath)
            except Exception as e:
                messagebox.showerror("错误", f"无法打开文件: {str(e)}")
        else:
            messagebox.showerror("错误", "文件不存在")

    def export_selected(self):
        """导出选中的文件"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("提示", "请先选择要导出的文件")
            return

        export_dir = filedialog.askdirectory(title="选择导出目录")
        if not export_dir:
            return

        files_to_export = [
            self.tree.item(item_id)['values'][4]
            for item_id in selection
            if os.path.exists(self.tree.item(item_id)['values'][4])
        ]

        if not files_to_export:
            messagebox.showerror("错误", "选中的文件不存在")
            return

        self._do_export_files(files_to_export, export_dir)

    def _do_export_files(self, files_to_export: list, export_dir: str,
                         status_label: str = "正在导出文件..."):
        """通用文件导出（后台线程执行），消除导出代码重复"""
        def do_export():
            success_count = 0
            failed_files = []

            for i, filepath in enumerate(files_to_export):
                try:
                    filename = os.path.basename(filepath)
                    dest = os.path.join(export_dir, filename)

                    counter = 1
                    base, ext = os.path.splitext(filename)
                    while os.path.exists(dest):
                        dest = os.path.join(export_dir, f"{base}_{counter}{ext}")
                        counter += 1

                    shutil.copy2(filepath, dest)
                    success_count += 1

                    progress = ((i + 1) / len(files_to_export)) * 100
                    self.safe_after(0, lambda p=progress: self.update_progress(p))
                except Exception as e:
                    failed_files.append((filepath, str(e)))

            self.safe_after(0, lambda: self.show_export_result(success_count, failed_files))

        threading.Thread(target=do_export, daemon=True).start()
        self.update_status(status_label)

    def show_export_result(self, success_count, failed_files):
        """显示导出结果"""
        self.update_progress(100)
        if failed_files:
            messagebox.showwarning("导出完成",
                                 f"成功导出 {success_count} 个文件\n"
                                 f"失败 {len(failed_files)} 个文件")
        else:
            messagebox.showinfo("导出完成", f"成功导出 {success_count} 个文件")
        self.update_status(f"导出完成: {success_count} 个文件")

    def delete_selected(self):
        """删除选中的文件（后台线程执行，批量删除优化）"""
        selection = self.tree.selection()
        if not selection:
            messagebox.showinfo("提示", "请先选择要删除的文件")
            return

        if not messagebox.askyesno("确认", f"确定要删除选中的 {len(selection)} 个文件吗？\n此操作不可恢复！"):
            return

        # 收集要删除的文件路径
        files_to_delete = []
        for item_id in selection:
            try:
                item = self.tree.item(item_id)
                values = item.get('values', [])
                if len(values) < 5:
                    print(f"警告: 项目数据不完整: {item}")
                    continue
                filepath = values[4]
                if os.path.exists(filepath):
                    files_to_delete.append(filepath)
                else:
                    print(f"文件不存在: {filepath}")
            except Exception as e:
                print(f"获取项目数据时出错: {e}")

        if not files_to_delete:
            messagebox.showerror("错误", "选中的文件不存在或数据不完整")
            return

        print(f"准备删除 {len(files_to_delete)} 个文件")  # 调试输出

        def progress_callback(completed, total):
            """进度回调"""
            progress = (completed / total) * 100
            self.safe_after(0, lambda: self.update_progress(progress))
            self.safe_after(0, lambda: self.update_status(f"正在删除... {completed}/{total}"))

        def do_delete():
            try:
                # 更新状态
                self.safe_after(0, lambda: self.update_status(f"正在批量删除 {len(files_to_delete)} 个文件..."))
                self.safe_after(0, lambda: self.update_progress(0))

                # 批量删除（带进度回调）
                success_count, failed_count, deleted_files, failed_files = self.safe_delete_batch(files_to_delete, progress_callback)
                print(f"删除完成: 成功 {success_count}, 失败 {failed_count}")  # 调试输出

                # 删除完成（仅传递真正删除成功的路径用于增量更新）
                self.safe_after(0, lambda: self.on_delete_complete(success_count, failed_count, deleted_files, failed_files))
            except Exception as e:
                print(f"删除过程出错: {e}")
                import traceback
                traceback.print_exc()
                self.safe_after(0, lambda: messagebox.showerror("错误", f"删除过程出错: {e}"))


        # 启动后台线程执行删除
        threading.Thread(target=do_delete, daemon=True).start()
        self.update_status("正在准备删除...")
        self.update_progress(0)

    def on_delete_complete(self, success_count, failed_count, deleted_paths=None, failed_paths=None):
        """删除完成回调（增量更新替代全量重扫描）"""
        self.update_progress(100)

        if failed_count > 0:
            messagebox.showwarning("删除结果",
                                 f"成功删除 {success_count} 个文件\n"
                                 f"失败 {failed_count} 个文件")
        else:
            messagebox.showinfo("删除结果", f"成功删除 {success_count} 个文件")

        # 增量更新数据并刷新界面（替代全量 scan_files）
        if deleted_paths:
            self._refresh_after_delete(deleted_paths)
        elif failed_paths:
            self.apply_filters()
        else:
            self.scan_files()

    def _remove_files_from_data(self, deleted_paths):
        """从内存数据中增量移除已删除的文件（避免全量重扫描）。

        Args:
            deleted_paths: 已删除文件的路径集合或列表。
        """
        path_set = set(deleted_paths)
        self.all_files = [f for f in self.all_files if f['path'] not in path_set]
        self.filtered_files = [f for f in self.filtered_files if f['path'] not in path_set]

    def _refresh_duplicate_groups_after_delete(self, deleted_paths):
        """删除文件后同步更新重复文件分组，避免重复视图保留陈旧条目。"""
        if not deleted_paths or not self.duplicate_groups:
            return

        path_set = set(deleted_paths)
        updated_groups = {}
        group_id = 0

        for files in self.duplicate_groups.values():
            remaining = [f for f in files if f['path'] not in path_set]
            if len(remaining) > 1:
                updated_groups[group_id] = self.sort_duplicates_by_priority(remaining)
                group_id += 1

        self.duplicate_groups = updated_groups
        self.update_duplicates_list()

    def _refresh_after_delete(self, deleted_paths):
        """删除后刷新界面（增量更新 + 刷新视图）。

        Args:
            deleted_paths: 已删除文件的路径列表。
        """
        try:
            self._remove_files_from_data(deleted_paths)
            self.update_stats()
            self.apply_filters()
            self.update_timeline()
            self._refresh_duplicate_groups_after_delete(deleted_paths)
        except Exception as e:
            # 增量更新异常时 fallback 到全量重扫描
            print(f"增量更新失败，回退到全量扫描: {e}")
            self.scan_files()

    def copy_path(self):
        """复制文件路径到剪贴板"""
        selection = self.tree.selection()
        if selection:
            item = self.tree.item(selection[0])
            filepath = item['values'][4]
            self.root.clipboard_clear()
            self.root.clipboard_append(filepath)
            self.update_status("路径已复制到剪贴板")

    def safe_delete_to_recycle(self, filepath):
        """安全地将文件移动到回收站（单文件版本，内部调用批量方法）"""
        success_count, failed_count, _, _ = self.safe_delete_batch([filepath], progress_callback=None)
        return success_count > 0

    def safe_delete_batch(self, filepaths, progress_callback=None):
        """批量删除文件到回收站（持久化 PowerShell 优化版）"""
        if not filepaths:
            print("警告: 没有文件需要删除")
            return (0, 0, [], [])

        print(f"开始删除 {len(filepaths)} 个文件到回收站...")

        # 尝试使用持久化 PowerShell 子进程（快速路径）
        try:
            with _PSPowerShellSession() as session:
                result = session.delete_files(filepaths, progress_callback)
                print(f"PowerShell 删除结果: 成功 {result[0]}, 失败 {result[1]}")
                return result
        except Exception as e:
            print(f"持久化 PowerShell 会话失败，回退到批次模式: {e}")
            import traceback
            traceback.print_exc()

        # Fallback：原有的批次启动方式
        return self._safe_delete_batch_fallback(filepaths, progress_callback)

    def _safe_delete_batch_fallback(self, filepaths, progress_callback=None):
        """批次启动 PowerShell 删除（fallback 路径）"""
        import tempfile

        total_files = len(filepaths)
        batch_size = 100
        total_success = 0
        total_failed = 0
        deleted_files = []
        failed_files = []

        for batch_start in range(0, total_files, batch_size):
            batch_end = min(batch_start + batch_size, total_files)
            batch = filepaths[batch_start:batch_end]

            temp_file = None
            try:
                with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', suffix='.txt', delete=False) as f:
                    temp_file = f.name
                    for filepath in batch:
                        f.write(filepath + '\n')

                ps_script = f"""
                Add-Type -AssemblyName Microsoft.VisualBasic
                $files = Get-Content -Path '{temp_file}' -Encoding UTF8
                $success = 0
                $failed = 0
                foreach ($file in $files) {{
                    if ([string]::IsNullOrWhiteSpace($file)) {{ continue }}
                    try {{
                        [Microsoft.VisualBasic.FileIO.FileSystem]::DeleteFile($file, 'OnlyErrorDialogs', 'SendToRecycleBin')
                        $success++
                    }} catch {{
                        $failed++
                    }}
                }}
                Write-Output "SUCCESS:$success"
                Write-Output "FAILED:$failed"
                """

                result = subprocess.run(
                    ['powershell', '-Command', ps_script],
                    capture_output=True,
                    text=True,
                    timeout=300
                )
                if result.returncode != 0:
                    raise RuntimeError(result.stderr.strip() or "PowerShell 删除命令执行失败")

                batch_success = 0
                batch_failed = 0
                for line in result.stdout.splitlines():
                    if line.startswith("SUCCESS:"):
                        batch_success = int(line.split(":")[1])
                    elif line.startswith("FAILED:"):
                        batch_failed = int(line.split(":")[1])

                actual_deleted = [path for path in batch if not os.path.exists(path)]
                actual_failed = [path for path in batch if os.path.exists(path)]
                total_success += len(actual_deleted)
                total_failed += len(actual_failed)
                deleted_files.extend(actual_deleted)
                failed_files.extend(actual_failed)

                completed = min(batch_end, total_files)
                if progress_callback:
                    progress_callback(completed, total_files)

            except subprocess.TimeoutExpired:
                print(f"第{batch_start // batch_size + 1}批删除超时")
                total_failed += len(batch)
                failed_files.extend(batch)
            except Exception as e:
                print(f"第{batch_start // batch_size + 1}批删除失败: {e}")
                total_failed += len(batch)
                failed_files.extend(batch)
            finally:
                if temp_file and os.path.exists(temp_file):
                    try:
                        os.remove(temp_file)
                    except Exception:
                        pass

        return (total_success, total_failed, deleted_files, failed_files)

    def cleanup_temp_files(self):
        """清理所有临时文件"""
        for temp_file in self.temp_files:
            try:
                if os.path.exists(temp_file):
                    os.remove(temp_file)
                    print(f"清理临时文件: {temp_file}")
            except Exception as e:
                print(f"清理临时文件失败: {temp_file} - {e}")
        self.temp_files.clear()

    def delete_images_in_groups(self):
        """一键删除有对应视频的图片文件
        
        在"名称分组"排序下，选中所有图片文件中那些有对应视频的，
        提示用户确认后批量删除。
        """
        if not self.filtered_files:
            messagebox.showinfo("提示", "请先扫描文件")
            return
        
        # 构建基础名称到文件的映射
        def get_base_name(name):
            base = os.path.splitext(name)[0]
            for suffix_pattern in _SUFFIX_PATTERNS:
                base = suffix_pattern.sub('', base)
            return base.strip().lower()
        
        # 收集有视频对应的图片文件
        base_to_files = defaultdict(list)
        for f in self.filtered_files:
            base = get_base_name(f['name'])
            base_to_files[base].append(f)
        
        # 找出有视频的图片
        images_to_delete = []
        for base, files in base_to_files.items():
            has_video = any(os.path.splitext(f['name'])[1].lower() in VIDEO_EXTS for f in files)
            has_image = any(os.path.splitext(f['name'])[1].lower() in IMAGE_EXTS for f in files)
            
            if has_video and has_image:
                # 该组同时有视频和图片，选择图片文件
                for f in files:
                    if os.path.splitext(f['name'])[1].lower() in IMAGE_EXTS:
                        images_to_delete.append(f)
        
        if not images_to_delete:
            messagebox.showinfo("提示", "没有找到有对应视频的图片文件")
            return
        
        # 计算总大小
        total_size = sum(f['size'] for f in images_to_delete)
        count = len(images_to_delete)
        
        # 确认对话框
        result = messagebox.askyesno(
            "确认删除图片",
            f"找到 {count} 个有对应视频的图片文件\n"
            f"总大小: {self.format_size(total_size)}\n\n"
            f"这些图片通常与视频重复，删除后可节省空间。\n"
            f"文件将移动到回收站，可以恢复。\n\n"
            f"确定要删除这些图片吗？"
        )
        
        if not result:
            return
        
        # 收集路径
        paths_to_delete = [f['path'] for f in images_to_delete]
        
        def do_delete():
            self.safe_after(0, lambda: self.update_status(f"正在删除 {count} 个图片文件..."))
            self.safe_after(0, lambda: self.update_progress(0))
            
            success_count, failed_count, deleted_files, failed_files = self.safe_delete_batch(paths_to_delete)
            
            self.safe_after(0, lambda: self.update_progress(100))
            if failed_count > 0:
                self.safe_after(0, lambda: messagebox.showwarning(
                    "删除完成",
                    f"成功删除 {success_count} 个图片\n"
                    f"失败 {failed_count} 个"
                ))
            else:
                self.safe_after(0, lambda: messagebox.showinfo(
                    "删除完成",
                    f"成功删除 {success_count} 个图片文件\n"
                    f"节省空间: {self.format_size(total_size)}"
                ))
            
            # 刷新列表
            self.safe_after(0, lambda: self._refresh_after_delete(deleted_files))
        
        threading.Thread(target=do_delete, daemon=True).start()

    def register_temp_file(self, filepath: str):
        """注册临时文件以便清理"""
        self.temp_files.append(filepath)

    def select_all(self):
        """全选（批量设置，避免逐个 selection_add 卡顿）"""
        all_items = self.tree.get_children()
        if all_items:
            self.tree.selection_set(all_items)
            self.update_status(f"已全选 {len(all_items)} 个文件")

    def select_inverse(self):
        """反选"""
        all_items = self.tree.get_children()
        selected = set(self.tree.selection())
        
        self.tree.selection_remove(*all_items)
        for item in all_items:
            if item not in selected:
                self.tree.selection_add(item)
        
        new_selected = len(self.tree.selection())
        self.update_status(f"已反选，当前选中 {new_selected} 个文件")

    def select_by_type_dialog(self):
        """弹出对话框，按文件类型选中列表中对应的行"""
        if not self.tree.get_children():
            messagebox.showinfo("提示", "列表为空")
            return

        dlg = tk.Toplevel(self.root)
        dlg.title("按类型选中")
        dlg.geometry("240x300")
        dlg.transient(self.root)
        dlg.grab_set()

        ttk.Label(dlg, text="选择要选中的文件类型:").pack(pady=8)

        vars_dlg = {}
        for ft in FILE_CATEGORIES:
            v = tk.BooleanVar(value=False)
            vars_dlg[ft] = v
            ttk.Checkbutton(dlg, text=ft, variable=v).pack(anchor=tk.W, padx=20)

        def apply():
            chosen = {ft for ft, v in vars_dlg.items() if v.get()}
            if not chosen:
                dlg.destroy()
                return
            self.tree.selection_remove(*self.tree.get_children())
            count = 0
            for item in self.tree.get_children():
                values = self.tree.item(item)['values']
                if values[1] in chosen:
                    self.tree.selection_add(item)
                    count += 1
            self.update_status(f"已按类型选中 {count} 个文件")
            dlg.destroy()

        ttk.Button(dlg, text="确定", command=apply).pack(pady=10)

    def clear_filters(self):
        """清除筛选条件"""
        self.search_var.set('')
        for var in self.type_vars.values():
            var.set(True)
        self.start_date.delete(0, tk.END)
        self.start_date.insert(0, "2020-01-01")
        self.end_date.delete(0, tk.END)
        self.end_date.insert(0, datetime.now().strftime("%Y-%m-%d"))
        self.min_size.delete(0, tk.END)
        self.min_size.insert(0, "0")
        self.max_size.delete(0, tk.END)
        self.max_size.insert(0, "10000")
        self.apply_filters()

    def select_all_types(self):
        """全选文件类型"""
        for var in self.type_vars.values():
            var.set(True)
        self.apply_filters()

    def deselect_all_types(self):
        """全不选文件类型"""
        for var in self.type_vars.values():
            var.set(False)
        self.apply_filters()

    def find_video_thumbnails(self):
        """查找视频缩略图文件 - 优化版"""
        video_path = self.thumbnail_path_var.get()
        if not video_path:
            # 尝试自动检测路径
            video_path = self.config.detect_wechat_video_path()
            if video_path:
                self.thumbnail_path_var.set(video_path)
                self.config.set('thumbnail_path', video_path)

        if not video_path or not os.path.exists(video_path):
            messagebox.showerror("错误", "视频目录不存在，请检查路径或手动选择")
            return

        # 保存当前路径到配置
        self.config.set('thumbnail_path', video_path)

        self.update_status("正在扫描视频缩略图...")
        self.update_progress(0)
        self.thumbnail_files = []
        # 修复：重置取消标志，防止上次取消后无法再次扫描
        self.scan_cancelled = False

        def scan_thumbnails():
            try:
                # 单次遍历收集文件
                file_list = []
                skip_dirs = {'.git', '__pycache__', 'node_modules'}
                show_hidden = self.config.get('show_hidden_files', False)

                for root_dir, dirs, files in os.walk(video_path, followlinks=False):
                    if self.scan_cancelled:
                        break

                    if not show_hidden:
                        dirs[:] = [d for d in dirs if not d.startswith('.')]
                    dirs[:] = [d for d in dirs if d not in skip_dirs]

                    rel_path = os.path.relpath(root_dir, video_path)
                    date_folder = "根目录" if rel_path == '.' else rel_path

                    for filename in files:
                        if self.scan_cancelled:
                            break

                        # 检查是否是缩略图文件
                        if '_thumb' in filename and filename.lower().endswith(('.jpg', '.jpeg', '.png')):
                            filepath = os.path.join(root_dir, filename)
                            file_list.append((filepath, filename, date_folder))

                total_files = len(file_list)
                processed = 0
                thumbnail_count = 0
                last_update = time.time()
                batch = []

                for filepath, filename, date_folder in file_list:
                    if self.scan_cancelled:
                        break

                    try:
                        stat = os.stat(filepath)
                        file_info = {
                            'path': filepath,
                            'name': filename,
                            'size': stat.st_size,
                            'mtime': stat.st_mtime,
                            'date_folder': date_folder,
                            'type': '图片'
                        }
                        batch.append(file_info)
                        thumbnail_count += 1

                        if len(batch) >= 50:
                            with self.data_lock:
                                self.thumbnail_files.extend(batch)
                            batch = []

                    except (OSError, PermissionError):
                        continue

                    processed += 1
                    current_time = time.time()
                    if current_time - last_update > 0.3:
                        progress = (processed / total_files) * 100 if total_files > 0 else 0
                        self.safe_after(0, lambda p=progress: self.update_progress(p))
                        self.safe_after(0, lambda p=processed, t=total_files, c=thumbnail_count:
                                        self.update_status(f"已扫描 {p}/{t} 个文件，找到 {c} 个缩略图..."))
                        last_update = current_time

                if batch:
                    with self.data_lock:
                        self.thumbnail_files.extend(batch)

                if not self.scan_cancelled:
                    self.safe_after(0, self.on_thumbnail_scan_complete)
            except Exception as e:
                self.safe_after(0, lambda: messagebox.showerror("错误", f"扫描失败: {str(e)}"))

        threading.Thread(target=scan_thumbnails, daemon=True).start()

    def on_thumbnail_scan_complete(self):
        """缩略图扫描完成回调"""
        self.update_progress(100)
        self.update_status(f"扫描完成，共找到 {len(self.thumbnail_files)} 个视频缩略图")
        self.update_thumbnails_list()
        self.switch_view('thumbnails')
        messagebox.showinfo("扫描完成", f"共找到 {len(self.thumbnail_files)} 个视频缩略图文件")

    def update_thumbnails_list(self):
        """更新缩略图列表显示"""
        # 清空现有项目
        children = self.thumbnails_tree.get_children()
        if children:
            self.thumbnails_tree.delete(*children)

        if not self.thumbnail_files:
            return

        # 按修改时间排序
        sorted_files = sorted(self.thumbnail_files, key=lambda x: x['mtime'], reverse=True)

        # 添加到列表
        for f in sorted_files:
            mtime_str = datetime.fromtimestamp(f['mtime']).strftime('%Y-%m-%d %H:%M:%S')
            size_str = self.format_size(f['size'])

            self.thumbnails_tree.insert('', tk.END, values=(
                f['name'],
                f['date_folder'],
                size_str,
                mtime_str,
                f['path']
            ))

    def on_thumbnail_select(self, event):
        """选中缩略图时的处理"""
        selection = self.thumbnails_tree.selection()
        if selection:
            item = self.thumbnails_tree.item(selection[0])
            filepath = item['values'][4]
            self.preview_file(filepath)

    def on_thumbnail_double_click(self, event):
        """双击打开缩略图文件"""
        selection = self.thumbnails_tree.selection()
        if selection:
            item = self.thumbnails_tree.item(selection[0])
            filepath = item['values'][4]
            self.open_file_path(filepath)

    def export_selected_thumbnails(self):
        """导出选中的缩略图文件"""
        selection = self.thumbnails_tree.selection()
        if not selection:
            messagebox.showinfo("提示", "请先选择要导出的缩略图")
            return

        export_dir = filedialog.askdirectory(title="选择导出目录")
        if not export_dir:
            return

        files_to_export = [
            self.thumbnails_tree.item(item_id)['values'][4]
            for item_id in selection
            if os.path.exists(self.thumbnails_tree.item(item_id)['values'][4])
        ]

        if not files_to_export:
            messagebox.showerror("错误", "选中的文件不存在")
            return

        self._do_export_files(files_to_export, export_dir, "正在导出缩略图...")

    def delete_selected_thumbnails(self):
        """删除选中的缩略图文件（后台线程执行，批量删除优化）"""
        selection = self.thumbnails_tree.selection()
        if not selection:
            messagebox.showinfo("提示", "请先选择要删除的缩略图")
            return

        if not messagebox.askyesno("确认", f"确定要删除选中的 {len(selection)} 个缩略图吗？\n此操作不可恢复！"):
            return

        # 收集要删除的文件路径
        files_to_delete = []
        for item_id in selection:
            item = self.thumbnails_tree.item(item_id)
            filepath = item['values'][4]
            if os.path.exists(filepath):
                files_to_delete.append(filepath)

        if not files_to_delete:
            messagebox.showerror("错误", "选中的文件不存在")
            return

        def progress_callback(completed, total):
            """进度回调"""
            progress = (completed / total) * 100
            self.safe_after(0, lambda: self.update_progress(progress))
            self.safe_after(0, lambda: self.update_status(f"正在删除缩略图... {completed}/{total}"))

        def do_delete():
            try:
                # 更新状态
                self.safe_after(0, lambda: self.update_status(f"正在批量删除 {len(files_to_delete)} 个缩略图..."))
                self.safe_after(0, lambda: self.update_progress(0))

                # 批量删除（带进度回调）
                success_count, failed_count, deleted_files, failed_files = self.safe_delete_batch(files_to_delete, progress_callback)

                # 删除完成（仅传递真正删除成功的路径）
                self.safe_after(0, lambda: self.on_thumbnail_delete_complete(success_count, failed_count, deleted_files, failed_files))
            except Exception as e:
                self.safe_after(0, lambda: messagebox.showerror("错误", f"删除过程出错: {e}"))

        # 启动后台线程执行删除
        threading.Thread(target=do_delete, daemon=True).start()
        self.update_status("正在准备删除...")
        self.update_progress(0)

    def on_thumbnail_delete_complete(self, success_count, failed_count, deleted_paths=None, failed_paths=None):
        """缩略图删除完成回调（增量更新替代全量重扫描）"""
        self.update_progress(100)

        if failed_count > 0:
            messagebox.showwarning("删除结果",
                                 f"成功删除 {success_count} 个缩略图\n"
                                 f"失败 {failed_count} 个文件")
        else:
            messagebox.showinfo("删除结果", f"成功删除 {success_count} 个缩略图")

        # 增量移除已删除的缩略图条目
        if deleted_paths:
            path_set = set(deleted_paths)
            self.thumbnail_files = [f for f in self.thumbnail_files if f['path'] not in path_set]
            self.update_thumbnails_list()
            # 同时从主数据中移除
            self._remove_files_from_data(deleted_paths)
            self.update_stats()
            self.apply_filters()
            self.update_timeline()
            self._refresh_duplicate_groups_after_delete(deleted_paths)
        elif failed_paths:
            self.update_thumbnails_list()
            self.update_stats()
            self.apply_filters()
            self.update_timeline()
        else:
            self.find_video_thumbnails()

    def find_duplicates(self):
        """查找重复文件 - 优化版（使用线程池并行计算MD5）"""
        if not self.all_files:
            messagebox.showinfo("提示", "请先扫描文件")
            return

        self.scan_cancelled = False
        self.update_status("正在查找重复文件...")
        self.update_progress(0)

        def scan_duplicates():
            try:
                # 按大小分组
                size_groups = defaultdict(list)
                for f in self.all_files:
                    size_groups[f['size']].append(f)

                # 只处理有重复的文件组
                duplicate_candidates = {size: files for size, files in size_groups.items() if len(files) > 1}

                if not duplicate_candidates:
                    self.safe_after(0, lambda: messagebox.showinfo("提示", "没有找到重复文件"))
                    self.safe_after(0, lambda: self.update_status("没有找到重复文件"))
                    return

                total_files = sum(len(files) for files in duplicate_candidates.values())
                processed = 0
                last_update = time.time()
                results = {}

                # 使用线程池并行计算完整 MD5，避免采样哈希导致误判删除
                with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
                    future_to_file = {}

                    # 提交所有任务
                    for size, files in duplicate_candidates.items():
                        for f in files:
                            future = executor.submit(self.calculate_md5, f['path'])
                            future_to_file[future] = f

                    # 收集结果
                    for future in as_completed(future_to_file):
                        if self.scan_cancelled:
                            executor.shutdown(wait=False)
                            break

                        f = future_to_file[future]
                        try:
                            md5 = future.result()
                            if md5:
                                if md5 not in results:
                                    results[md5] = []
                                results[md5].append(f)
                        except Exception as e:
                            print(f"计算MD5时出错: {f['path']} - {e}")

                        processed += 1
                        current_time = time.time()
                        if current_time - last_update > 0.3:
                            progress = (processed / total_files) * 100 if total_files > 0 else 0
                            self.safe_after(0, lambda p=progress: self.update_progress(p))
                            self.safe_after(0, lambda p=processed, t=total_files:
                                            self.update_status(f"正在分析... {p}/{t}"))
                            last_update = current_time

                if self.scan_cancelled:
                    self.safe_after(0, lambda: self.update_status("重复文件扫描已取消"))
                    return

                # 构建重复文件组
                duplicates = {}
                group_id = 0
                for md5, dup_files in results.items():
                    if len(dup_files) > 1:
                        sorted_files = self.sort_duplicates_by_priority(dup_files)
                        duplicates[group_id] = sorted_files
                        group_id += 1

                with self.data_lock:
                    self.duplicate_groups = duplicates
                self.safe_after(0, self.on_duplicate_scan_complete)

            except Exception as e:
                self.safe_after(0, lambda: messagebox.showerror("错误", f"查找重复文件失败: {str(e)}"))

        threading.Thread(target=scan_duplicates, daemon=True).start()

    def calculate_md5(self, filepath: str, chunk_size: int = 8192) -> Optional[str]:
        """计算文件完整 MD5。"""
        try:
            md5 = hashlib.md5()

            with open(filepath, 'rb') as f:
                for chunk in iter(lambda: f.read(chunk_size), b''):
                    md5.update(chunk)
            return md5.hexdigest()

        except (OSError, PermissionError, IOError) as e:
            print(f"计算MD5失败: {filepath} - {e}")
            return None
        except Exception as e:
            print(f"计算MD5时发生未知错误: {filepath} - {e}")
            return None

    def has_suffix_number(self, filename):
        """
        检测文件名是否带有后缀序号
        匹配常见模式: file_1.jpg, file(1).jpg, file (1).jpg,
                      file_copy.jpg, file - 副本.jpg, file(2).jpg 等
        返回 True 表示有后缀序号（优先级低，建议删除）

        使用模块级预编译的 _SUFFIX_PATTERNS，避免重复编译正则。
        """
        base, ext = os.path.splitext(filename)
        for pattern in _SUFFIX_PATTERNS:
            if pattern.search(base):
                return True
        return False

    def sort_duplicates_by_priority(self, files):
        """
        对一组重复文件按保留优先级排序
        规则:
        1. 优先保留修改时间最晚的
        2. 时间相同时，优先保留无后缀序号的
        返回排序后的列表，第一个为建议保留的文件
        """
        def sort_key(f):
            has_suffix = self.has_suffix_number(f['name'])
            # 排序: 时间越大越靠前(取负数)，无后缀的靠前(False=0 < True=1)
            return (-f['mtime'], has_suffix)

        return sorted(files, key=sort_key)

    def on_duplicate_scan_complete(self):
        """重复文件扫描完成"""
        self.update_progress(100)
        self.update_duplicates_list()

        total_dups = sum(len(files) - 1 for files in self.duplicate_groups.values())
        wasted_space = sum(
            sum(f['size'] for f in files[1:])
            for files in self.duplicate_groups.values()
        )

        self.update_status(f"找到 {len(self.duplicate_groups)} 组重复文件，"
                          f"可删除 {total_dups} 个文件，节省 {self.format_size(wasted_space)}")

        messagebox.showinfo("重复文件扫描完成",
                          f"找到 {len(self.duplicate_groups)} 组重复文件\n"
                          f"建议删除 {total_dups} 个重复文件\n"
                          f"预计可节省空间: {self.format_size(wasted_space)}\n\n"
                          f"保留规则:\n"
                          f"  1. 优先保留修改时间最晚的版本\n"
                          f"  2. 时间相同时保留无后缀序号的版本\n\n"
                          f"绿色行=建议保留  红色行=建议删除")

    def update_duplicates_list(self):
        """更新重复文件列表"""
        children = self.duplicates_tree.get_children()
        if children:
            self.duplicates_tree.delete(*children)

        for group_id, files in self.duplicate_groups.items():
            for i, f in enumerate(files):
                mtime_str = datetime.fromtimestamp(f['mtime']).strftime('%Y-%m-%d %H:%M:%S')
                # 第一个文件为建议保留，其余为建议删除
                if i == 0:
                    suggestion = '★ 保留'
                    tag = 'keep'
                    reason = '最新'
                    if self.has_suffix_number(f['name']):
                        reason = '最新'
                    else:
                        reason = '最新/原始'
                else:
                    has_suffix = self.has_suffix_number(f['name'])
                    if f['mtime'] < files[0]['mtime']:
                        reason = '较早版本'
                    elif has_suffix:
                        reason = '带序号副本'
                    else:
                        reason = '重复副本'
                    suggestion = f'✗ 删除({reason})'
                    tag = 'delete'

                self.duplicates_tree.insert('', tk.END, values=(
                    group_id + 1,
                    suggestion,
                    f['name'],
                    self.format_size(f['size']),
                    mtime_str,
                    f['path']
                ), tags=(tag,))

    def delete_duplicate_selected(self):
        """删除建议删除的重复文件（每组保留第一个，批量删除优化）"""
        if not self.duplicate_groups:
            return

        # 计算待删除数量
        to_delete = []
        for files in self.duplicate_groups.values():
            for f in files[1:]:  # 跳过第一个（建议保留）
                to_delete.append(f)

        if not to_delete:
            messagebox.showinfo("提示", "没有需要删除的文件")
            return

        total_size = sum(f['size'] for f in to_delete)
        if not messagebox.askyesno("确认删除",
            f"将删除每组中标记为\"建议删除\"的文件：\n\n"
            f"  待删除: {len(to_delete)} 个文件\n"
            f"  释放空间: {self.format_size(total_size)}\n\n"
            f"每组中修改时间最晚（且无后缀序号）的文件会被保留。\n"
            f"删除的文件将移动到回收站，可以恢复。\n\n"
            f"确定继续？"):
            return

        def do_delete():
            # 收集所有要删除的文件路径
            files_to_delete = [f['path'] for f in to_delete]

            # 更新状态
            self.safe_after(0, lambda: self.update_status(f"正在批量删除 {len(files_to_delete)} 个重复文件..."))
            self.safe_after(0, lambda: self.update_progress(50))

            # 一次性批量删除
            success_count, failed_count, deleted_files, failed_files = self.safe_delete_batch(files_to_delete)

            # 计算释放的空间
            deleted_path_set = set(deleted_files)
            saved_space = sum(f['size'] for f in to_delete if f['path'] in deleted_path_set)

            self.safe_after(0, lambda: self.update_progress(100))
            if failed_count > 0:
                self.safe_after(0, lambda: messagebox.showwarning(
                    "删除完成",
                    f"成功删除 {success_count} 个重复文件\n"
                    f"失败 {failed_count} 个文件\n"
                    f"释放了 {self.format_size(saved_space)} 空间"
                ))
            else:
                self.safe_after(0, lambda: messagebox.showinfo(
                    "删除完成",
                    f"删除了 {success_count} 个重复文件\n"
                    f"释放了 {self.format_size(saved_space)} 空间"
                ))
            self.safe_after(0, lambda: self._after_duplicate_delete(deleted_files))

        # 启动后台线程执行删除
        threading.Thread(target=do_delete, daemon=True).start()
        self.update_status("正在准备删除...")
        self.update_progress(0)

    def _after_duplicate_delete(self, deleted_paths):
        """重复文件删除后同步主列表、时间线和重复文件视图。"""
        if deleted_paths:
            self._refresh_after_delete(deleted_paths)
        self.find_duplicates()

    def export_duplicate_list(self):
        """导出重复文件列表"""
        if not self.duplicate_groups:
            messagebox.showinfo("提示", "没有重复文件数据")
            return

        filepath = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("CSV文件", "*.csv")],
            initialfile="duplicates_list.txt"
        )

        if not filepath:
            return

        try:
            with open(filepath, 'w', encoding='utf-8') as f:
                f.write("重复文件列表\n")
                f.write("=" * 80 + "\n")
                f.write("规则: 优先保留修改时间最晚的版本；时间相同时保留无后缀序号的版本\n")
                f.write("=" * 80 + "\n\n")

                for group_id, files in self.duplicate_groups.items():
                    f.write(f"\n第 {group_id + 1} 组 ({len(files)} 个文件):\n")
                    f.write("-" * 60 + "\n")
                    for i, file_info in enumerate(files):
                        if i == 0:
                            label = "[★ 保留]"
                        else:
                            label = "[✗ 建议删除]"
                        f.write(f"  {label} {file_info['name']}\n")
                        f.write(f"         路径: {file_info['path']}\n")
                        f.write(f"         大小: {self.format_size(file_info['size'])}\n")
                        f.write(f"         修改时间: {datetime.fromtimestamp(file_info['mtime']).strftime('%Y-%m-%d %H:%M:%S')}\n")
                        has_suffix = self.has_suffix_number(file_info['name'])
                        f.write(f"         带后缀序号: {'是' if has_suffix else '否'}\n\n")

            messagebox.showinfo("完成", f"列表已保存到:\n{filepath}")
        except Exception as e:
            messagebox.showerror("错误", f"保存失败: {str(e)}")

    def clean_temp_files(self):
        """清理临时文件（批量删除优化）"""
        if not self.all_files:
            messagebox.showinfo("提示", "请先扫描文件")
            return

        if not messagebox.askyesno("确认", "这将清理所有临时文件和缓存文件。\n确定继续？"):
            return

        # 使用常量定义的临时文件模式
        # 收集所有要删除的临时文件
        files_to_delete = []
        for f in self.all_files:
            folder_name = os.path.basename(os.path.dirname(f['path']))
            if any(pattern in folder_name for pattern in TEMP_PATTERNS):
                files_to_delete.append(f)

        if not files_to_delete:
            messagebox.showinfo("提示", "没有找到临时文件")
            return

        def do_delete():
            # 收集文件路径
            paths_to_delete = [f['path'] for f in files_to_delete]
            expected_size = sum(f['size'] for f in files_to_delete)

            # 更新状态
            self.safe_after(0, lambda: self.update_status(f"正在批量清理 {len(files_to_delete)} 个临时文件..."))
            self.safe_after(0, lambda: self.update_progress(50))

            # 一次性批量删除
            success_count, failed_count, deleted_files, failed_files = self.safe_delete_batch(paths_to_delete)

            # 计算实际删除的大小
            deleted_path_set = set(deleted_files)
            deleted_size = sum(f['size'] for f in files_to_delete if f['path'] in deleted_path_set)

            self.safe_after(0, lambda: self.update_progress(100))
            if failed_count > 0:
                self.safe_after(0, lambda: messagebox.showwarning(
                    "清理完成",
                    f"成功删除 {success_count} 个临时文件\n"
                    f"失败 {failed_count} 个文件\n"
                    f"释放了 {self.format_size(deleted_size)} 空间"
                ))
            else:
                self.safe_after(0, lambda: messagebox.showinfo(
                    "清理完成",
                    f"删除了 {success_count} 个临时文件\n"
                    f"释放了 {self.format_size(deleted_size)} 空间"
                ))
            # 增量更新替代全量重扫描
            self.safe_after(0, lambda: self._refresh_after_delete(deleted_files))

        # 启动后台线程执行删除
        threading.Thread(target=do_delete, daemon=True).start()
        self.update_status("正在准备清理...")
        self.update_progress(0)

    def organize_by_date(self):
        """按日期整理文件"""
        if not self.filtered_files:
            messagebox.showinfo("提示", "没有文件可整理")
            return

        target_dir = filedialog.askdirectory(title="选择目标目录")
        if not target_dir:
            return

        def do_organize():
            organized_count = 0
            failed_files = []

            for i, f in enumerate(self.filtered_files):
                try:
                    date = datetime.fromtimestamp(f['mtime'])
                    year_dir = os.path.join(target_dir, str(date.year))
                    month_dir = os.path.join(year_dir, f"{date.month:02d}")
                    os.makedirs(month_dir, exist_ok=True)

                    dest = os.path.join(month_dir, f['name'])
                    counter = 1
                    base, ext = os.path.splitext(f['name'])
                    while os.path.exists(dest):
                        dest = os.path.join(month_dir, f"{base}_{counter}{ext}")
                        counter += 1

                    shutil.copy2(f['path'], dest)
                    organized_count += 1

                    progress = ((i + 1) / len(self.filtered_files)) * 100
                    self.safe_after(0, lambda p=progress: self.update_progress(p))
                except Exception as e:
                    failed_files.append((f['path'], str(e)))

            self.safe_after(0, lambda: messagebox.showinfo("整理完成",
                f"成功整理 {organized_count} 个文件\n"
                f"失败 {len(failed_files)} 个文件"))

        threading.Thread(target=do_organize, daemon=True).start()
        self.update_status("正在整理文件...")

    def batch_rename(self):
        """批量重命名"""
        messagebox.showinfo("提示", "批量重命名功能开发中...")

    def show_statistics(self):
        """显示统计图表"""
        stats_window = tk.Toplevel(self.root)
        stats_window.title("统计图表")
        stats_window.geometry("800x600")

        # 创建简单的文本统计
        text = tk.Text(stats_window, wrap=tk.WORD, padx=20, pady=20)
        text.pack(fill=tk.BOTH, expand=True)

        if not self.all_files:
            text.insert(tk.END, "请先扫描文件")
            return

        # 统计信息
        total_size = sum(f['size'] for f in self.all_files)
        type_stats = defaultdict(lambda: {'count': 0, 'size': 0})
        year_stats = defaultdict(lambda: {'count': 0, 'size': 0})

        for f in self.all_files:
            type_stats[f['type']]['count'] += 1
            type_stats[f['type']]['size'] += f['size']
            year = datetime.fromtimestamp(f['mtime']).year
            year_stats[year]['count'] += 1
            year_stats[year]['size'] += f['size']

        report = f"""
{'='*60}
                    微信文件统计报告
{'='*60}

总体统计:
  总文件数: {len(self.all_files):,}
  总大小: {self.format_size(total_size)}

按文件类型统计:
{'-'*60}
"""
        for file_type, stats in sorted(type_stats.items(), key=lambda x: -x[1]['size']):
            percentage = (stats['size'] / total_size) * 100 if total_size > 0 else 0
            bar = '█' * int(percentage / 2)
            report += f"  {file_type:12s} {stats['count']:8,} 个  {self.format_size(stats['size']):15s}  ({percentage:5.1f}%) {bar}\n"

        report += f"\n按年份统计:\n{'-'*60}\n"
        for year in sorted(year_stats.keys(), reverse=True):
            stats = year_stats[year]
            report += f"  {year}年: {stats['count']:8,} 个文件, {self.format_size(stats['size'])}\n"

        report += f"\n{'='*60}\n"

        text.insert(tk.END, report)
        text.config(state=tk.DISABLED)

    def generate_full_report(self):
        """生成完整报告"""
        if not self.all_files:
            messagebox.showinfo("提示", "请先扫描文件")
            return

        report_path = filedialog.asksaveasfilename(
            defaultextension=".txt",
            filetypes=[("文本文件", "*.txt"), ("HTML文件", "*.html")],
            initialfile="wechat_files_report.txt"
        )

        if not report_path:
            return

        try:
            with open(report_path, 'w', encoding='utf-8') as f:
                f.write("=" * 80 + "\n")
                f.write("微信文件统计报告\n")
                f.write(f"生成时间: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}\n")
                f.write(f"扫描目录: {self.folder_path.get()}\n")
                f.write("=" * 80 + "\n\n")

                # 总体统计
                total_size = sum(file['size'] for file in self.all_files)
                f.write(f"总文件数: {len(self.all_files)}\n")
                f.write(f"总大小: {self.format_size(total_size)}\n\n")

                # 按类型统计
                f.write("按文件类型统计:\n")
                f.write("-" * 40 + "\n")
                type_stats = defaultdict(lambda: {'count': 0, 'size': 0})
                for file in self.all_files:
                    t = file['type']
                    type_stats[t]['count'] += 1
                    type_stats[t]['size'] += file['size']

                for file_type, stats in sorted(type_stats.items(), key=lambda x: -x[1]['size']):
                    f.write(f"{file_type}:\n")
                    f.write(f"  数量: {stats['count']}\n")
                    f.write(f"  大小: {self.format_size(stats['size'])}\n\n")

                # 按日期统计
                f.write("\n按年份统计:\n")
                f.write("-" * 40 + "\n")
                year_stats = defaultdict(lambda: {'count': 0, 'size': 0})
                for file in self.all_files:
                    year = datetime.fromtimestamp(file['mtime']).year
                    year_stats[year]['count'] += 1
                    year_stats[year]['size'] += file['size']

                for year in sorted(year_stats.keys(), reverse=True):
                    stats = year_stats[year]
                    f.write(f"{year}年: {stats['count']} 个文件, {self.format_size(stats['size'])}\n")

                # 大文件列表
                f.write("\n\n最大的100个文件:\n")
                f.write("-" * 80 + "\n")
                sorted_files = sorted(self.all_files, key=lambda x: -x['size'])[:100]
                for i, file in enumerate(sorted_files, 1):
                    f.write(f"{i}. {file['name']}\n")
                    f.write(f"   大小: {self.format_size(file['size'])}\n")
                    f.write(f"   路径: {file['path']}\n\n")

            messagebox.showinfo("完成", f"报告已保存到:\n{report_path}")
        except Exception as e:
            messagebox.showerror("错误", f"生成报告失败: {str(e)}")

    def show_settings(self):
        """显示设置"""
        settings_window = tk.Toplevel(self.root)
        settings_window.title("设置")
        settings_window.geometry("400x400")
        settings_window.transient(self.root)
        settings_window.grab_set()

        # 视频缩略图路径设置
        frame = ttk.Frame(settings_window, padding=20)
        frame.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frame, text="视频缩略图默认路径:").pack(anchor=tk.W, pady=(0, 5))
        thumb_var = tk.StringVar(value=self.config.get('thumbnail_path', ''))
        thumb_entry = ttk.Entry(frame, textvariable=thumb_var, width=50)
        thumb_entry.pack(fill=tk.X, pady=(0, 10))

        ttk.Button(frame, text="浏览...",
                  command=lambda: self._browse_thumb_path(thumb_var)).pack(anchor=tk.E, pady=(0, 20))

        # 显示隐藏文件选项
        hidden_var = tk.BooleanVar(value=self.config.get('show_hidden_files', False))
        ttk.Checkbutton(frame, text="显示隐藏文件",
                       variable=hidden_var).pack(anchor=tk.W, pady=(0, 10))

        # 批量大小设置
        ttk.Label(frame, text="批量处理大小:").pack(anchor=tk.W, pady=(0, 5))
        batch_var = tk.StringVar(value=str(self.config.get('batch_size', DEFAULT_BATCH_SIZE)))
        batch_entry = ttk.Entry(frame, textvariable=batch_var, width=10)
        batch_entry.pack(anchor=tk.W, pady=(0, 20))

        # 按钮
        btn_frame = ttk.Frame(frame)
        btn_frame.pack(fill=tk.X, pady=(20, 0))

        def save_settings():
            self.config.set('thumbnail_path', thumb_var.get())
            self.config.set('show_hidden_files', hidden_var.get())
            try:
                batch_size = int(batch_var.get())
                if batch_size > 0:
                    self.config.set('batch_size', batch_size)
            except ValueError:
                pass
            messagebox.showinfo("设置", "设置已保存")
            settings_window.destroy()

        ttk.Button(btn_frame, text="保存", command=save_settings).pack(side=tk.RIGHT, padx=5)
        ttk.Button(btn_frame, text="取消", command=settings_window.destroy).pack(side=tk.RIGHT, padx=5)

    def _browse_thumb_path(self, var):
        """浏览视频缩略图路径"""
        path = filedialog.askdirectory(initialdir=var.get() or ".")
        if path:
            var.set(path)

    def show_help(self):
        """显示帮助"""
        help_text = """
微信文件查看器高级版 - 使用说明

📁 基本操作:
  • 点击"浏览"选择微信文件目录
  • 点击"扫描"加载文件列表
  • 使用左侧筛选面板过滤文件

🔍 筛选功能:
  • 搜索: 按文件名搜索
  • 文件类型: 勾选要显示的类型
  • 日期范围: 设置开始和结束日期
  • 文件大小: 设置最小和最大大小(MB)

📊 视图切换:
  • 列表视图: 详细的文件列表
  • 时间线视图: 按时间分组显示
  • 重复文件: 查找并管理重复文件

📤 导出功能:
  • 选中要导出的文件(可多选)
  • 点击"导出选中"
  • 选择导出目录

🛠️ 工具功能:
  • 清理临时文件: 删除缓存和临时文件
  • 查找重复文件: 检测重复文件并清理
  • 查找视频缩略图: 查找视频文件的缩略图(_thumb)
  • 按日期整理: 将文件按年月归档

⚡ 快捷键:
  • Ctrl+O: 选择文件夹
  • F5: 重新扫描
  • Ctrl+A: 全选
  • Delete: 删除选中文件

💡 提示:
  • 首次扫描可能需要较长时间
  • 大量文件时请耐心等待
  • 删除操作会移动到回收站
        """
        messagebox.showinfo("使用说明", help_text)

    def show_about(self):
        """显示关于"""
        messagebox.showinfo("关于",
                          "微信文件查看器高级版 v2.1\n\n"
                          "功能特点:\n"
                          "• 多视图浏览(列表/时间线/重复文件/视频缩略图)\n"
                          "• 强大的筛选和搜索功能\n"
                          "• 图片预览\n"
                          "• 批量导出和删除\n"
                          "• 重复文件检测和清理\n"
                          "• 视频缩略图查找和管理\n"
                          "• 统计报告生成\n\n"
                          "用于浏览和管理微信聊天记录中的文件")

def show_error_dialog(title, message):
    """显示错误对话框"""
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(title, message)
        root.destroy()
    except:
        print(f"错误: {title}\n{message}")

def main():
    # 检查依赖
    if not PIL_AVAILABLE:
        print("警告: 未安装Pillow，图片预览功能将不可用")
        print("请运行: pip install Pillow")

    try:
        root = tk.Tk()
        app = WeChatFileViewerAdvanced(root)
        root.mainloop()
    except Exception as e:
        error_msg = f"程序发生错误:\n{str(e)}\n\n请检查:\n1. 文件路径是否正确\n2. 是否有足够权限\n3. 依赖是否完整安装"
        show_error_dialog("程序错误", error_msg)
        raise

if __name__ == "__main__":
    main()
