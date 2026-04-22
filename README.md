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

```bat
start_web_app_windows.bat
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
