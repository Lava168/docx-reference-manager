# docx-reference-manager — 文档参考文献自动排序工具

[English](README.md)

自动将 `.docx` 文档中 `[N]` 格式的参考文献引用按正文出现顺序重新编号，并同步重排文末参考文献列表。兼容 **WPS Office** 和 **Microsoft Word**。

## 功能特性

- **引用分析** — 扫描文档，报告引用统计：总数、未引用文献、顺序违规等
- **自动重排** — 按正文首次出现顺序重新编号所有 `[N]` 引用，同步调整参考文献列表
- **多种界面** — 命令行 (CLI)、图形界面 (GUI)、WPS Office 加载项
- **中英双语** — 支持"参考文献"和"References"等多种标题格式
- **保留格式** — 完整保留原文档的字体、样式、颜色、图片等格式

## 快速开始

### 安装

```bash
pip install -e .
```

### 命令行使用

```bash
# 分析引用状态
docx-ref analyze 论文.docx

# 重排参考文献（输出为 论文_reordered.docx）
docx-ref reorder 论文.docx

# 指定输出路径
docx-ref reorder 论文.docx -o 论文_排序后.docx

# 显示详细编号映射
docx-ref reorder 论文.docx -v

# 自定义参考文献标题
docx-ref reorder paper.docx --ref-heading "References"
```

### 图形界面

```bash
docx-ref gui
```

### Python 接口

```python
from ref_manager import CitationAnalyzer, ReferenceReorderer

# 分析
analyzer = CitationAnalyzer()
report = analyzer.analyze_file("论文.docx")
print(report.to_text())

# 重排
reorderer = ReferenceReorderer()
result = reorderer.reorder("论文.docx", "论文_排序后.docx")
print(f"更新了 {result.citations_updated} 处引用")
```

## WPS Office 插件

详见 [wps_plugin/README.md](wps_plugin/README.md)。

### 快速安装

1. 安装 Python 包：`pip install -e .`
2. 启动本地服务：`python wps_plugin/server.py`
3. 在 WPS 中加载插件：开发工具 → 加载项 → 从文件夹加载 → 选择 `wps_plugin/`
4. 使用功能区中的"参考文献"选项卡

## 工作原理

1. **扫描**：查找正文中所有 `[N]` 引用（参考文献标题之前的段落）
2. **排序**：记录每个唯一引用编号的首次出现位置
3. **映射**：根据出现顺序创建 `旧编号 → 新编号` 的映射表
4. **替换**：更新正文中所有 `[N]` 为新编号
5. **重排**：按新编号重新排列文末参考文献列表

### 示例

**处理前：**
```
正文：  "... 研究发现[3] ... 方法[1] ... 结果[2] ..."
文献：  [1] 张三等.  [2] 李四等.  [3] 王五等.
```

**处理后：**
```
正文：  "... 研究发现[1] ... 方法[2] ... 结果[3] ..."
文献：  [1] 王五等.  [2] 张三等.  [3] 李四等.
```

## 支持的引用格式

- `[1]`、`[2]`、`[3]` — 标准编号引用
- `[1][2][3]` — 连续引用
- 与正文混排

## 项目结构

```
docx-reference-manager/
├── ref_manager/          # Python 核心库
│   ├── scanner.py        # 引用扫描与提取
│   ├── reorder.py        # 重排引擎
│   ├── analyzer.py       # 分析与报告
│   ├── cli.py            # 命令行接口
│   └── gui.py            # 图形界面
├── wps_plugin/           # WPS Office 加载项
│   ├── plugin.json       # 加载项配置
│   ├── ribbon.xml        # 功能区配置
│   ├── index.html        # 任务窗格界面
│   ├── js/main.js        # 加载项逻辑
│   ├── css/style.css     # 样式
│   └── server.py         # HTTP 桥接服务
├── tests/                # 单元测试
├── pyproject.toml        # Python 打包配置
└── requirements.txt      # 依赖
```

## 开发

```bash
# 安装开发依赖
pip install -e ".[dev]"

# 运行测试
pytest

# 带覆盖率的测试
pytest --cov=ref_manager
```

## 依赖

- Python ≥ 3.8
- python-docx ≥ 0.8.11
- lxml ≥ 4.9.0

## 许可证

MIT
