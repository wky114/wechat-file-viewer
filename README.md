# WeChat File Viewer Advanced v2.1

微信聊天文件智能管理器 — 批量处理、智能分类、重复检测、视频缩略图预览的桌面 GUI 工具。

## 项目简介

微信在日常使用中会产生大量聊天文件（图片、视频、文档等），散落在复杂的目录结构中，难以管理和清理。本工具提供了一个图形化界面，帮助用户**快速浏览、搜索、分类、预览和清理**微信聊天文件，支持重复文件检测、视频缩略图查找、批量导出等高级功能。

## 核心功能

### 文件浏览与搜索
- 递归扫描微信文件目录，支持按文件名关键词实时搜索
- 按文件类型筛选：图片、视频、文档、音频、压缩包、数据库等 8 大类
- 按日期范围筛选，快速定位特定时间段的文件
- 按文件大小筛选，找出占用空间的大文件

### 三种视图模式
- **列表视图**：标准表格展示，支持列头排序（名称、大小、类型、修改时间）
- **时间线视图**：按年/月/日分组展示文件，直观查看文件时间分布
- **缩略图视图**：以网格形式展示图片和视频缩略图，可视化浏览

### 重复文件检测
- 基于 MD5 哈希值精确匹配重复文件
- 智能分组：同一文件的多个副本自动归为一组
- 智能保留策略：优先保留修改时间最晚、文件名最短（无后缀序号）的版本
- 一键批量删除重复文件，释放磁盘空间

### 视频缩略图查找
- 自动扫描微信生成的视频缩略图，与原视频文件关联
- 支持视频第一帧截图预览（需安装 FFmpeg）
- 缩略图网格浏览，右键菜单操作

### 文件预览
- 图片即时预览（支持 JPG/PNG/GIF/BMP/WebP 等）
- 视频第一帧预览（通过 FFmpeg 提取）
- 预览缓存机制，避免重复加载

### 批量操作
- 批量导出文件到指定目录，自动处理重名冲突
- 批量删除文件（移至回收站，可恢复）
- 按日期自动整理文件到 `年/月` 目录结构
- 批量重命名文件
- 清理临时文件（temp/cache/tmp）

### 性能优化
- 多线程扫描，线程池并发处理（默认 4 线程）
- UI 更新节流（0.5 秒间隔），扫描 10,000+ 文件不卡顿
- 大文件 MD5 只计算前 10MB，平衡速度与准确性
- 批量插入列表（每批 500 条），减少 UI 渲染开销
- 图片预览缓存，避免重复解码
- 持久化 PowerShell 会话，批量删除文件时避免反复启动进程

## 技术栈

| 组件 | 技术 |
|------|------|
| 语言 | Python 3.6+ |
| GUI 框架 | tkinter + ttk |
| 图片处理 | Pillow (PIL) |
| 视频处理 | FFmpeg（可选，用于视频预览） |
| 文件哈希 | hashlib (MD5) |
| 并发 | ThreadPoolExecutor |
| 回收站 | PowerShell (Windows) / send2trash (跨平台) |
| 配置 | JSON 文件持久化 |

## 环境要求

- **操作系统**：Windows 10/11（回收站功能依赖 PowerShell）
- **Python**：3.6 或更高版本
- **依赖库**：Pillow（图片预览）
- **可选工具**：FFmpeg（视频预览功能）

## 快速部署

### 1. 克隆仓库

```bash
git clone https://github.com/wky114/media_duplicate_cleaner.git
cd media_duplicate_cleaner
```

### 2. 安装依赖

```bash
pip install -r requirements.txt
```

### 3.（可选）安装 FFmpeg

视频预览功能需要 FFmpeg。如果不需要此功能可跳过。

- 下载：https://ffmpeg.org/download.html
- 解压后将 `bin` 目录添加到系统 PATH 环境变量
- 验证安装：`ffmpeg -version`

### 4. 运行程序

```bash
python wechat_file_viewer_advanced_v2.1.py
```

## 使用指南

### 基本操作流程

1. **启动程序** — 运行脚本后打开 GUI 窗口
2. **选择文件夹** — 点击「浏览」按钮选择微信文件目录，或使用自动检测的默认路径
3. **开始扫描** — 点击「扫描」按钮或按 `F5`，等待扫描完成
4. **筛选文件** — 使用搜索框、类型复选框、日期范围进行筛选
5. **预览文件** — 单击文件列表中的项目，右侧预览区即时显示内容
6. **批量操作** — 多选文件后进行导出、删除、重命名等操作

### 微信文件目录位置

微信文件默认存储在以下位置：

```
Windows:
  %USERPROFILE%\Documents\WeChat Files\{微信号}\Files\
  %USERPROFILE%\Documents\WeChat Files\{微信号}\Video\
  %USERPROFILE%\Documents\xwechat_files\{微信号}\msg\video\

macOS (需手动指定):
  ~/Library/Containers/com.tencent.xinWeChat/Data/Library/Application Support/com.tencent.xinWeChat/
```

### 视图切换

| 视图 | 说明 | 适用场景 |
|------|------|----------|
| 列表视图 | 标准表格，支持排序 | 精确查找、批量操作 |
| 时间线视图 | 按时间分组 | 查看文件时间分布 |
| 缩略图视图 | 网格缩略图 | 可视化浏览图片/视频 |
| 重复文件 | 重复文件分组 | 清理重复文件 |

### 快捷键

| 快捷键 | 功能 |
|--------|------|
| `F5` | 重新扫描 |
| `Ctrl+O` | 选择文件夹 |
| `Ctrl+A` | 全选 |
| `Ctrl+F` | 聚焦搜索框 |
| `Delete` | 删除选中文件 |
| `Enter` | 执行搜索 |

### 右键菜单

- **文件列表**：打开文件、打开所在目录、复制路径、导出、删除
- **缩略图**：打开文件、打开所在目录、复制路径、删除
- **重复文件**：打开文件、打开所在目录、复制路径、删除

## 支持的文件类型

| 类别 | 格式 |
|------|------|
| 图片 | JPG, JPEG, PNG, GIF, BMP, WebP, ICO, TIFF, SVG, HEIC, RAW |
| 视频 | MP4, AVI, MOV, MKV, FLV, WMV, M4V, 3GP, MPEG, TS, WebM |
| 文档 | PDF, DOC, DOCX, XLS, XLSX, PPT, PPTX, TXT, CSV, RTF, MD, HTML, XML, JSON |
| 音频 | MP3, WAV, WMA, AAC, M4A, OGG, FLAC, OPUS, M4P |
| 压缩包 | ZIP, RAR, 7Z, TAR, GZ, BZ2, XZ |
| 数据库 | DB, DAT, SQLite, IDX |
| 可执行文件 | EXE, DLL, MSI, BAT, CMD, SH, PY, JAR |

## 项目结构

```
wechat_viewer_project_v2.0/
├── wechat_file_viewer_advanced_v2.1.py   # 主程序（约 2900 行）
├── wechat_viewer_config.json              # 运行时配置文件（自动生成）
├── requirements.txt                       # Python 依赖
├── README.md                              # 项目说明
└── .gitignore                             # Git 忽略规则
```

## 配置文件

程序首次运行后会自动生成 `wechat_viewer_config.json`，保存以下配置：

```json
{
  "last_folder": "上次打开的目录",
  "thumbnail_path": "缩略图目录",
  "window_size": { "width": 1600, "height": 1000 },
  "batch_size": 1000,
  "auto_scan": false,
  "show_hidden_files": true
}
```

## AI 辅助开发说明

本项目在开发过程中使用了 AI 辅助编程工具，主要应用场景：

- **代码重构**：从单文件 v1.x 重构为结构更清晰的 v2.x，优化类和方法组织
- **性能优化**：分析扫描瓶颈，设计多线程方案和 UI 节流策略
- **Bug 修复**：排查视频缩略图删除、PowerShell 编码等问题
- **代码审查**：检查边界条件、异常处理、线程安全性

核心架构设计、功能需求定义、业务逻辑决策均由开发者完成。

## 许可证

MIT License

## 作者

[wky114](https://github.com/wky114)
