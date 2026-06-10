# Word 文档格式化工具

本项目提供一个本地网页界面，用于上传 `.docx` 文档并按可配置规则自动格式化 Word 文档。

## 功能

- 页面设置：纸张、方向、页边距、自定义尺寸
- 章标题：字体、字号、位置、加粗、章前分页
- 节标题：字体、字号、位置、加粗
- 3级款标题：编号字体、标题字体、字号、位置、加粗
- 正文：编号字体、正文字体、字号、位置、加粗

## macOS 启动

```bash
cd /Users/kongzeyu/Desktop/AI/doc_formatter
./start_web_app_macos.command
```

浏览器访问：

```text
http://127.0.0.1:8765/
```

## Windows 启动

### 系统要求

- Windows 10 或 Windows 11
- Python 3.10 或更高版本
- 首次安装依赖时需要连接互联网
- 推荐系统带有 `winget`（Windows 10/11 通常已自带）

项目所需的 Python 包已经记录在文件夹内的 `requirements.txt`：

- `python-docx`：读取和修改 `.docx` 文档
- `legacy-cgi`：Python 3.13 的网页上传兼容支持
- `pyinstaller`：生成 Windows 可执行文件，仅打包时使用

### 首次运行

从 GitHub 下载并解压项目后，双击：

```text
start_web_app_windows.bat
```

启动脚本会自动完成以下操作：

1. 检查电脑上是否已有可用的 Python。
2. 如果没有 Python，使用 `winget` 安装 Python 3.13。
3. 根据 `requirements.txt` 安装所需依赖。
4. 启动本地服务并自动打开浏览器。

浏览器地址：

```text
http://127.0.0.1:8765/
```

也可以先单独双击下面的文件安装环境：

```bat
install_windows_dependencies.bat
```

安装完成后，再双击 `start_web_app_windows.bat`。

### 无法自动安装 Python

如果系统没有 `winget`，请从 Python 官网安装 Python 3.10 或更高版本：

```text
https://www.python.org/downloads/windows/
```

安装时勾选 `Add Python to PATH`，然后重新双击
`install_windows_dependencies.bat`。

如果依赖下载失败，请检查网络或代理设置，然后再次运行安装脚本。

### 停止应用

关闭启动脚本的命令行窗口，或在窗口中按 `Ctrl+C`。

### Windows 手动安装

也可以在项目文件夹中打开命令提示符，执行：

```bat
python -m pip install -r requirements.txt
python web_app.py
```

## 命令行格式化

```bash
python3 word_formatter.py input.docx output.docx
```

## 打包

macOS：

```bash
./build_macos_executable.sh
```

Windows：

```bat
build_windows_exe.bat
```
