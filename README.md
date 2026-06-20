# Link Clipboard — 链接批量复制工具

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.8+-green.svg)](https://www.python.org/)

> 🎯 专为 **腾讯 ima** 知识库导入设计：每次双击空格，自动复制下一批 10 条链接到剪贴板，你只管 Ctrl+V。

## 📖 背景

腾讯 ima 支持导入外部链接作为知识库内容，但**每次最多 10 条**。当你有成百上千条链接需要导入时，手动分批复制粘贴极其繁琐。

Link Clipboard 读取你的链接文件（CSV / Excel），按每 10 条一批展示，通过**全局监听空格键**自动切换批次并复制到剪贴板。你只需在 ima 导入窗口反复按 **两次空格 → Ctrl+V**，就能快速完成所有链接的导入。

## ✨ 功能

- 📂 支持 CSV 和 Excel（`.xlsx` / `.xls`）文件
- 📋 每批 10 条链接，自动复制到剪贴板
- ⌨️ 全局监听空格键：**双击空格**切换到下一批
- 🔄 批次自动循环（到达末尾后回到第一批）
- 🖼️ 可视化界面显示当前批次的标题和链接

## 🚀 快速开始

### 安装依赖

```bash
pip install -r requirements.txt
```

### 运行

```bash
python link_clipboard.py
```

Windows 用户可直接双击 `启动.bat`。

### 使用流程

1. 准备一个链接文件（CSV 或 Excel），需包含 `标题` 和 `链接` 两列（可选 `创建时间` 列）

   | 标题 | 链接 | 创建时间 |
   |------|------|----------|
   | 示例标题 | https://example.com | 2024-01-01 |

2. 点击"加载文件"，选择你的链接文件
3. 打开腾讯 ima 的导入链接窗口
4. **双击空格** → 程序自动复制下一批 10 条链接到剪贴板
5. **Ctrl+V** 粘贴到 ima → 点击导入
6. 重复第 4-5 步，直到所有链接导入完毕

## 📁 项目结构

```
link-clipboard/
├── link_clipboard.py      # 主程序
├── requirements.txt       # Python 依赖
├── test_links.csv         # 测试数据（20条示例链接）
├── test_links.xlsx        # 测试数据（Excel 格式）
├── 启动.bat               # Windows 一键启动
├── LICENSE                # MIT 许可证
└── README.md
```

## 🔧 依赖

| 包 | 用途 |
|---|------|
| `pyperclip` | 跨平台剪贴板操作 |
| `openpyxl` | 读取 Excel 文件 |
| `keyboard` | 全局键盘事件监听 |

## ⚙️ 自定义批次大小

修改 `link_clipboard.py` 第 23 行的 `batch_size`：

```python
self.batch_size = 10  # 改成你需要的数量
```

## 📄 许可证

MIT © 2026

---

## Link Clipboard — Batch Link Copier

> 🎯 Designed for **Tencent ima** knowledge base import: double-tap Space to copy the next batch of 10 links, then Ctrl+V.

### Background

Tencent ima supports importing external links as knowledge base content, but **only 10 at a time**. Link Clipboard reads your link files (CSV/Excel), displays links in batches of 10, and automatically copies each batch to your clipboard on double-space.

### Features

- 📂 CSV and Excel (`.xlsx`/`.xls`) support
- 📋 10 links per batch, auto-copied to clipboard
- ⌨️ Global hotkey: **double-tap Space** to advance to next batch
- 🔄 Auto-loop (wraps to first batch after the last)
- 🖼️ Visual UI showing current batch titles and links

### Quick Start

```bash
pip install -r requirements.txt
python link_clipboard.py
```

### Usage

1. Prepare a link file with `标题` (title) and `链接` (link) columns
2. Click "加载文件" to load your file
3. Open ima's import window
4. **Double-tap Space** → next batch of 10 links is copied
5. **Ctrl+V** to paste into ima
6. Repeat 4-5 until done

### License

MIT
