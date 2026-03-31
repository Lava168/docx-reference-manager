# WPS Office Plugin / WPS 加载项

## Installation / 安装方法

### Method 1: WPS Developer Tools / 开发者工具加载

1. Open WPS Writer / 打开WPS文字
2. Go to **Developer** → **Add-ins** / 开发工具 → 加载项
3. Click **Load Add-in from Folder** / 从文件夹加载加载项
4. Select the `wps_plugin/` directory / 选择 `wps_plugin/` 目录
5. The "参考文献" tab will appear in the ribbon / 功能区将出现"参考文献"选项卡

### Method 2: With HTTP Backend / 使用 HTTP 后端

1. Install the Python package:
   ```bash
   cd ..
   pip install -e .
   ```

2. Start the local server:
   ```bash
   python wps_plugin/server.py
   ```

3. Load the WPS add-in (see Method 1)

4. In `js/main.js`, set `useHttpMode = true`

### Method 3: CLI Only / 仅使用命令行

If you don't need the WPS integration, use the CLI tool directly:

```bash
# Analyze
docx-ref analyze your_document.docx

# Reorder
docx-ref reorder your_document.docx -o output.docx
```

## Architecture / 架构

```
WPS Office UI  ←→  WPS Add-in (HTML/JS)  ←→  Python Backend (server.py)
                                                    ↓
                                            ref_manager (Python)
                                                    ↓
                                            python-docx / lxml
```

The WPS add-in provides a taskpane UI and communicates with the Python
backend through a local HTTP server. The Python backend handles all
document processing using the `ref_manager` library.
