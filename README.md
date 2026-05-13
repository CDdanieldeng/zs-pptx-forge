# ZS PPTX 编辑助手

基于 LangGraph ReAct + Qwen 的对话式 PowerPoint 编辑工具。上传 PPTX 文件，用自然语言描述修改需求，agent 自动调用工具完成操作并返回预览图。

---

## 快速开始

```bash
# 后端
cd backend
python -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env   # 填写 QWEN_API_KEY 等
python -m uvicorn main:app --reload --host 0.0.0.0 --port 8000

# 前端
cd frontend
npm install && npm run dev
```

系统依赖：`soffice`（LibreOffice）和 `pdftoppm`（Poppler）用于渲染预览图。
- macOS：`brew install libreoffice poppler`
- Ubuntu：`sudo apt install libreoffice poppler-utils`

---

## 支持的 PPTX 操作

### 第一层：文字 / 颜色 / 背景

| 操作 | 示例指令 |
|------|---------|
| **修改标题字体颜色** | 把第3页标题字体改成红色 |
| **修改正文字体颜色** | 把第2页所有正文文字改成深蓝色 |
| **修改全部文字颜色** | 把第5页所有文字都改成白色 |
| **修改指定文字颜色** | 把"Segment 1"这几个字改成橙色 |
| **替换文字内容** | 把第1页的"旧标题"改成"新标题" |
| **设置背景颜色** | 把第3页背景设为浅蓝色（#ADD8E6） |

> **颜色格式**：支持 6 位 HEX，如 `FF0000`（红）、`ADD8E6`（浅蓝），可带或不带 `#` 前缀。

---

### 第二层：表格操作

| 操作 | 示例指令 |
|------|---------|
| **修改单元格文字** | 把第3页表格第2行第3列改成"新内容" |
| **修改单元格背景色** | 把第3页表格第1行第1列背景色改成灰色 |
| **添加行** | 在第3页表格末尾加一行 |
| **删除行** | 删除第3页表格的第2行（从0开始计数） |
| **添加列** | 在第3页表格末尾加一列 |
| **删除列** | 删除第3页表格的第1列 |

> **注意**：`table_index`、`row`、`col` 均从 **0** 开始计数。多表格的页面按从上到下顺序索引。

---

### 第二层：形状移动

| 操作 | 示例指令 |
|------|---------|
| **移动形状** | 把第2页标题往下移 1.5 厘米 |
| **移动指定形状** | 把"Google Shape;151;p24"向右移 2 厘米 |

> **坐标单位**：厘米（cm），正值向右/向下，负值向左/向上。形状名称可通过 `get_slide_info` 查看。

---

### 查询操作

| 操作 | 示例指令 |
|------|---------|
| **查看幻灯片结构** | 第3页有哪些内容？ |
| **查看表格数据** | 第3页表格里有什么？ |

Agent 会自动调用 `get_slide_info` 返回：
- 所有形状（名称、占位符类型、文字内容、位置坐标）
- 所有表格（行数、列数、单元格内容）
- 背景颜色

---

## 暂不支持的操作

以下操作目前不在支持范围内：

| 类别 | 说明 |
|------|------|
| 动画效果 | 添加/修改进入、退出动画 |
| 图表数据 | 修改折线图、柱状图的数据点 |
| 新增/删除幻灯片 | 添加页、删除页、复制页 |
| 母版/主题修改 | 全局字体、配色方案、背景图片 |
| 图片替换 | 替换幻灯片中的图片内容 |
| 复杂布局 | 智能对齐、分布间距 |

---

## 技术架构

```
用户输入
  │
  ▼
FastAPI /chat 接口
  │
  ▼
LangGraph ReAct Agent（Qwen-max）
  │  ┌──────────────────────────────────────────┐
  ├─▶│ get_slide_info    → 读取幻灯片结构摘要     │
  ├─▶│ set_font_color    → 修改字体颜色           │
  ├─▶│ set_background_color → 修改背景色          │
  ├─▶│ replace_text      → 替换文字内容           │
  ├─▶│ set_table_cell_*  → 修改表格单元格         │
  ├─▶│ add/delete_table_row/col → 增删行列        │
  ├─▶│ move_shape        → 移动形状位置           │
  └─▶│ render_preview    → 渲染 JPEG 预览图       │
     └──────────────────────────────────────────┘
  │
  ▼
返回文字回复 + 预览图 URL
```

**底层实现**：所有 PPTX 修改通过 `lxml` 直接操作解压后的 `slide*.xml` 文件，不依赖 python-pptx 高层 API，避免重打包时破坏原有样式。

---

## 环境变量（`backend/.env`）

| 变量 | 说明 | 默认值 |
|------|------|--------|
| `QWEN_API_KEY` | 通义千问 API Key | 必填 |
| `QWEN_BASE_URL` | API Base URL | 必填 |
| `QWEN_MODEL` | 模型名称 | `qwen-plus` |
| `SOFFICE_PATH` | LibreOffice 可执行路径 | `soffice` |
| `PDFTOPPM_PATH` | pdftoppm 可执行路径 | `pdftoppm` |
| `CORS_ORIGINS` | 前端允许的域名 | `http://localhost:5173` |
