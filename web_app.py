#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Local web interface for the Word formatter.
"""

from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import quote
import cgi
import html
import os
import tempfile
import threading
import time
import webbrowser

from word_formatter import format_word_document


HOST = "127.0.0.1"
PORT = 8765
MAX_UPLOAD_BYTES = 50 * 1024 * 1024


PAPER_SIZES = {
    "a3": (29.7, 42.0, "A3"),
    "a4": (21.0, 29.7, "A4"),
    "a5": (14.8, 21.0, "A5"),
    "a6": (10.5, 14.8, "A6"),
    "b4": (25.0, 35.3, "B4"),
    "b5": (17.6, 25.0, "B5"),
    "letter": (21.59, 27.94, "Letter"),
    "legal": (21.59, 35.56, "Legal"),
    "executive": (18.41, 26.67, "Executive"),
    "tabloid": (27.94, 43.18, "Tabloid"),
    "statement": (13.97, 21.59, "Statement"),
    "folio": (21.59, 33.02, "Folio"),
    "quarto": (21.5, 27.5, "Quarto"),
    "envelope_dl": (11.0, 22.0, "Envelope DL"),
    "envelope_c5": (16.2, 22.9, "Envelope C5"),
    "envelope_c4": (22.9, 32.4, "Envelope C4"),
    "envelope_10": (10.48, 24.13, "Envelope #10"),
}


PAGE = """<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Word 文档格式化工具</title>
  <style>
    :root {
      color-scheme: light;
      --ink: #1f2933;
      --muted: #66717d;
      --line: #d7dee6;
      --panel: #ffffff;
      --field: #f7fafc;
      --band: #eef4f8;
      --accent: #0f766e;
      --accent-dark: #0b5f58;
      --danger: #b42318;
    }
    * { box-sizing: border-box; }
    body {
      margin: 0;
      min-height: 100vh;
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", "Microsoft YaHei", sans-serif;
      color: var(--ink);
      background: linear-gradient(180deg, #f7fafc 0%, #edf3f7 100%);
    }
    .shell {
      width: min(1180px, calc(100% - 32px));
      margin: 0 auto;
      padding: 34px 0 56px;
    }
    header {
      display: flex;
      justify-content: space-between;
      gap: 20px;
      align-items: flex-end;
      margin-bottom: 22px;
    }
    h1 {
      margin: 0 0 8px;
      font-size: 30px;
      line-height: 1.2;
      letter-spacing: 0;
    }
    .subhead {
      margin: 0;
      color: var(--muted);
      font-size: 15px;
      line-height: 1.6;
    }
    .status-pill {
      flex: 0 0 auto;
      border: 1px solid var(--line);
      border-radius: 999px;
      padding: 8px 12px;
      color: var(--accent-dark);
      background: #f3fbf9;
      font-size: 13px;
      font-weight: 650;
    }
    main {
      display: grid;
      grid-template-columns: minmax(360px, 0.9fr) minmax(420px, 1.1fr);
      gap: 20px;
      align-items: start;
    }
    .panel {
      background: var(--panel);
      border: 1px solid var(--line);
      border-radius: 8px;
      box-shadow: 0 14px 35px rgba(21, 38, 54, 0.08);
    }
    .upload, .settings {
      padding: 22px;
    }
    .dropzone {
      position: relative;
      display: grid;
      place-items: center;
      min-height: 260px;
      border: 2px dashed #9eb0bd;
      border-radius: 8px;
      background: var(--band);
      text-align: center;
      transition: border-color 160ms ease, background 160ms ease;
    }
    .dropzone.is-dragover {
      border-color: var(--accent);
      background: #e2f6f2;
    }
    .file-input {
      position: absolute;
      inset: 0;
      opacity: 0;
      cursor: pointer;
    }
    .icon {
      width: 54px;
      height: 54px;
      margin: 0 auto 16px;
      color: var(--accent);
    }
    .drop-title {
      margin: 0 0 8px;
      font-size: 19px;
      font-weight: 720;
    }
    .file-name {
      min-height: 24px;
      margin: 14px 0 0;
      color: var(--muted);
      font-size: 14px;
      overflow-wrap: anywhere;
    }
    .actions {
      display: flex;
      align-items: center;
      gap: 12px;
      margin-top: 18px;
    }
    button {
      min-height: 44px;
      padding: 0 18px;
      border: 0;
      border-radius: 6px;
      background: var(--accent);
      color: #fff;
      font-size: 15px;
      font-weight: 700;
      cursor: pointer;
    }
    button:hover { background: var(--accent-dark); }
    button:disabled {
      cursor: not-allowed;
      background: #9aa8b3;
    }
    .message {
      margin: 0;
      color: var(--muted);
      font-size: 14px;
      overflow-wrap: anywhere;
    }
    .settings h2 {
      margin: 0 0 16px;
      font-size: 18px;
      letter-spacing: 0;
    }
    fieldset {
      margin: 0 0 18px;
      padding: 0 0 18px;
      border: 0;
      border-bottom: 1px solid #e8edf2;
    }
    fieldset:last-of-type {
      margin-bottom: 0;
      padding-bottom: 0;
      border-bottom: 0;
    }
    legend {
      padding: 0;
      margin: 0 0 12px;
      font-size: 15px;
      font-weight: 750;
    }
    .grid {
      display: grid;
      grid-template-columns: repeat(2, minmax(0, 1fr));
      gap: 12px;
    }
    .grid-four {
      display: grid;
      grid-template-columns: repeat(4, minmax(0, 1fr));
      gap: 10px;
    }
    label.control {
      display: grid;
      gap: 6px;
      color: var(--muted);
      font-size: 13px;
      font-weight: 650;
    }
    select, input[type="number"], input[type="text"] {
      width: 100%;
      min-height: 38px;
      border: 1px solid #c8d2dc;
      border-radius: 6px;
      background: var(--field);
      color: var(--ink);
      font: inherit;
      font-size: 14px;
      padding: 8px 10px;
    }
    input[type="number"] {
      appearance: textfield;
    }
    .check-row {
      display: flex;
      flex-wrap: wrap;
      gap: 12px 18px;
      margin-top: 12px;
    }
    .check {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      color: var(--ink);
      font-size: 14px;
      font-weight: 650;
    }
    .check input {
      width: 17px;
      height: 17px;
      accent-color: var(--accent);
    }
    .custom-size {
      display: none;
      margin-top: 12px;
    }
    .custom-size.is-visible {
      display: grid;
    }
    .hint {
      margin: 8px 0 0;
      color: var(--muted);
      font-size: 13px;
      line-height: 1.5;
    }
    .error { color: var(--danger); }
    @media (max-width: 880px) {
      .shell { width: min(100% - 24px, 1180px); padding-top: 24px; }
      header { display: block; }
      .status-pill { display: inline-flex; margin-top: 14px; }
      main { grid-template-columns: 1fr; }
      .upload, .settings { padding: 16px; }
      .dropzone { min-height: 220px; }
      .actions { align-items: stretch; flex-direction: column; }
      button { width: 100%; }
    }
    @media (max-width: 560px) {
      .grid, .grid-four { grid-template-columns: 1fr; }
    }
  </style>
</head>
<body>
  <div class="shell">
    <header>
      <div>
        <h1>Word 文档格式化工具</h1>
        <p class="subhead">上传 .docx 文档，并在处理前调整页面和标题规则。</p>
      </div>
      <div class="status-pill">本地处理</div>
    </header>
    <form id="uploadForm" action="/format" method="post" enctype="multipart/form-data">
      <main>
        <section class="panel upload">
          <label class="dropzone" id="dropzone">
            <input class="file-input" id="fileInput" name="document" type="file" accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" required>
            <div>
              <svg class="icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/>
                <path d="M14 2v6h6"/>
                <path d="M12 18v-6"/>
                <path d="m9 15 3 3 3-3"/>
              </svg>
              <p class="drop-title">拖入 Word 文件，或点击选择</p>
              <p class="subhead">仅支持 .docx，单个文件最大 50 MB。</p>
              <p class="file-name" id="fileName"></p>
            </div>
          </label>
          <div class="actions">
            <button id="submitBtn" type="submit" disabled>开始格式化</button>
            <p class="message" id="message">等待选择文档</p>
          </div>
        </section>

        <section class="panel settings">
          <h2>格式规则</h2>
          <fieldset>
            <legend>页面设置</legend>
            <div class="grid">
              <label class="control">纸张格式
                <select id="paperSize" name="paper_size">
                  <option value="a4" selected>A4 - 21.0 x 29.7 cm</option>
                  <option value="a3">A3 - 29.7 x 42.0 cm</option>
                  <option value="a5">A5 - 14.8 x 21.0 cm</option>
                  <option value="a6">A6 - 10.5 x 14.8 cm</option>
                  <option value="b4">B4 - 25.0 x 35.3 cm</option>
                  <option value="b5">B5 - 17.6 x 25.0 cm</option>
                  <option value="letter">Letter - 21.59 x 27.94 cm</option>
                  <option value="legal">Legal - 21.59 x 35.56 cm</option>
                  <option value="executive">Executive - 18.41 x 26.67 cm</option>
                  <option value="tabloid">Tabloid - 27.94 x 43.18 cm</option>
                  <option value="statement">Statement - 13.97 x 21.59 cm</option>
                  <option value="folio">Folio - 21.59 x 33.02 cm</option>
                  <option value="quarto">Quarto - 21.5 x 27.5 cm</option>
                  <option value="envelope_dl">Envelope DL - 11.0 x 22.0 cm</option>
                  <option value="envelope_c5">Envelope C5 - 16.2 x 22.9 cm</option>
                  <option value="envelope_c4">Envelope C4 - 22.9 x 32.4 cm</option>
                  <option value="envelope_10">Envelope #10 - 10.48 x 24.13 cm</option>
                  <option value="custom">自定义尺寸</option>
                </select>
              </label>
              <label class="control">方向
                <select name="orientation">
                  <option value="portrait" selected>纵向</option>
                  <option value="landscape">横向</option>
                </select>
              </label>
            </div>
            <div class="grid custom-size" id="customSize">
              <label class="control">自定义宽度 cm
                <input name="custom_width" type="number" min="1" max="60" step="0.01" value="21.0">
              </label>
              <label class="control">自定义高度 cm
                <input name="custom_height" type="number" min="1" max="60" step="0.01" value="29.7">
              </label>
            </div>
            <div class="grid-four" style="margin-top: 12px;">
              <label class="control">上边距 cm
                <input name="margin_top" type="number" min="0" max="10" step="0.01" value="2.54">
              </label>
              <label class="control">下边距 cm
                <input name="margin_bottom" type="number" min="0" max="10" step="0.01" value="2.54">
              </label>
              <label class="control">左边距 cm
                <input name="margin_left" type="number" min="0" max="10" step="0.01" value="3.17">
              </label>
              <label class="control">右边距 cm
                <input name="margin_right" type="number" min="0" max="10" step="0.01" value="3.17">
              </label>
            </div>
            <p class="hint">预设覆盖 Word 常见纸张，选择自定义尺寸可输入任意 Word 可接受的页面大小。</p>
          </fieldset>

          <fieldset>
            <legend>章标题</legend>
            <div class="grid">
              <label class="control">字体
                <input name="chapter_font" type="text" value="黑体">
              </label>
              <label class="control">字号 pt
                <input name="chapter_size" type="number" min="6" max="72" step="0.5" value="16">
              </label>
              <label class="control">位置
                <select name="chapter_alignment">
                  <option value="left">左对齐</option>
                  <option value="center" selected>居中</option>
                  <option value="right">右对齐</option>
                  <option value="justify">两端对齐</option>
                </select>
              </label>
              <label class="control">识别规则
                <input name="chapter_pattern" type="text" value="第X章" readonly>
              </label>
            </div>
            <div class="check-row">
              <label class="check"><input name="chapter_bold" type="checkbox" checked> 加粗</label>
              <label class="check"><input name="chapter_page_break" type="checkbox" checked> 章前分页</label>
            </div>
          </fieldset>

          <fieldset>
            <legend>节标题</legend>
            <div class="grid">
              <label class="control">字体
                <input name="section_font" type="text" value="楷体_GB2312">
              </label>
              <label class="control">字号 pt
                <input name="section_size" type="number" min="6" max="72" step="0.5" value="14">
              </label>
              <label class="control">位置
                <select name="section_alignment">
                  <option value="left">左对齐</option>
                  <option value="center" selected>居中</option>
                  <option value="right">右对齐</option>
                  <option value="justify">两端对齐</option>
                </select>
              </label>
              <label class="control">识别规则
                <input name="section_pattern" type="text" value="第X节" readonly>
              </label>
            </div>
            <div class="check-row">
              <label class="check"><input name="section_bold" type="checkbox"> 加粗</label>
            </div>
          </fieldset>

          <fieldset>
            <legend>3级款标题</legend>
            <div class="grid">
              <label class="control">编号字体
                <input name="article_number_font" type="text" value="Times New Roman">
              </label>
              <label class="control">标题字体
                <input name="article_text_font" type="text" value="黑体">
              </label>
              <label class="control">字号 pt
                <input name="article_size" type="number" min="6" max="72" step="0.5" value="10.5">
              </label>
              <label class="control">位置
                <select name="article_alignment">
                  <option value="left" selected>左对齐</option>
                  <option value="center">居中</option>
                  <option value="right">右对齐</option>
                  <option value="justify">两端对齐</option>
                </select>
              </label>
              <label class="control">识别规则
                <input name="article_pattern" type="text" value="1.1.1 标题" readonly>
              </label>
            </div>
            <div class="check-row">
              <label class="check"><input name="article_bold" type="checkbox"> 加粗</label>
            </div>
          </fieldset>

          <fieldset>
            <legend>正文</legend>
            <div class="grid">
              <label class="control">编号字体
                <input name="paragraph_number_font" type="text" value="Times New Roman">
              </label>
              <label class="control">正文字体
                <input name="paragraph_text_font" type="text" value="宋体">
              </label>
              <label class="control">字号 pt
                <input name="paragraph_size" type="number" min="6" max="72" step="0.5" value="10.5">
              </label>
              <label class="control">位置
                <select name="paragraph_alignment">
                  <option value="left" selected>左对齐</option>
                  <option value="center">居中</option>
                  <option value="right">右对齐</option>
                  <option value="justify">两端对齐</option>
                </select>
              </label>
              <label class="control">识别规则
                <input name="paragraph_pattern" type="text" value="1.1.1.1 或 (1)" readonly>
              </label>
            </div>
            <div class="check-row">
              <label class="check"><input name="paragraph_bold" type="checkbox"> 加粗</label>
            </div>
          </fieldset>
        </section>
      </main>
    </form>
  </div>
  <script>
    const form = document.getElementById('uploadForm');
    const fileInput = document.getElementById('fileInput');
    const fileName = document.getElementById('fileName');
    const submitBtn = document.getElementById('submitBtn');
    const message = document.getElementById('message');
    const dropzone = document.getElementById('dropzone');
    const paperSize = document.getElementById('paperSize');
    const customSize = document.getElementById('customSize');

    function setFileState() {
      const file = fileInput.files[0];
      if (!file) {
        submitBtn.disabled = true;
        fileName.textContent = '';
        message.textContent = '等待选择文档';
        message.classList.remove('error');
        return;
      }
      fileName.textContent = file.name;
      submitBtn.disabled = !file.name.toLowerCase().endsWith('.docx');
      message.textContent = submitBtn.disabled ? '请选择 .docx 文件' : '已选择文档，可以开始处理';
      message.classList.toggle('error', submitBtn.disabled);
    }

    function syncCustomSize() {
      customSize.classList.toggle('is-visible', paperSize.value === 'custom');
    }

    ['dragenter', 'dragover'].forEach((eventName) => {
      dropzone.addEventListener(eventName, (event) => {
        event.preventDefault();
        dropzone.classList.add('is-dragover');
      });
    });

    ['dragleave', 'drop'].forEach((eventName) => {
      dropzone.addEventListener(eventName, () => dropzone.classList.remove('is-dragover'));
    });

    fileInput.addEventListener('change', setFileState);
    paperSize.addEventListener('change', syncCustomSize);
    form.addEventListener('submit', async (event) => {
      event.preventDefault();
      const file = fileInput.files[0];
      if (!file || !file.name.toLowerCase().endsWith('.docx')) {
        setFileState();
        return;
      }

      submitBtn.disabled = true;
      message.textContent = '正在格式化，请稍候...';
      message.classList.remove('error');

      try {
        const response = await fetch('/format', {
          method: 'POST',
          body: new FormData(form),
        });

        if (!response.ok) {
          const errorText = await response.text();
          const errorPage = new DOMParser().parseFromString(errorText, 'text/html');
          const errorMessage = errorPage.getElementById('message');
          throw new Error(errorMessage ? errorMessage.textContent.trim() : '格式化失败');
        }

        const blob = await response.blob();
        const disposition = response.headers.get('Content-Disposition') || '';
        let outputName = file.name.replace(/\.docx$/i, '_formatted.docx');
        const encodedMatch = disposition.match(/filename\\*=UTF-8''([^;]+)/);
        const plainMatch = disposition.match(/filename="([^"]+)"/);
        if (encodedMatch) {
          outputName = decodeURIComponent(encodedMatch[1]);
        } else if (plainMatch && plainMatch[1]) {
          outputName = plainMatch[1];
        }

        const downloadUrl = URL.createObjectURL(blob);
        const link = document.createElement('a');
        link.href = downloadUrl;
        link.download = outputName;
        document.body.appendChild(link);
        link.click();
        link.remove();
        URL.revokeObjectURL(downloadUrl);

        message.textContent = '格式化完成，可以继续选择文件';
      } catch (error) {
        message.textContent = error.message || '格式化失败，请重试';
        message.classList.add('error');
      } finally {
        const currentFile = fileInput.files[0];
        submitBtn.disabled = !currentFile || !currentFile.name.toLowerCase().endsWith('.docx');
      }
    });
    syncCustomSize();
  </script>
</body>
</html>
"""


def field_value(form, name, default=""):
    if name not in form:
        return default
    field = form[name]
    if isinstance(field, list):
        field = field[0]
    return field.value


def field_float(form, name, default, min_value, max_value):
    try:
        value = float(field_value(form, name, default))
    except (TypeError, ValueError):
        value = float(default)
    return max(min_value, min(max_value, value))


def field_checked(form, name):
    return name in form


def field_text(form, name, default):
    return field_value(form, name, default).strip() or default


def field_alignment(form, name, default):
    value = field_value(form, name, default)
    if value not in ("left", "center", "right", "justify"):
        return default
    return value


def build_config_overrides(form):
    paper_key = field_value(form, "paper_size", "a4")
    if paper_key == "custom":
        width = field_float(form, "custom_width", 21.0, 1.0, 60.0)
        height = field_float(form, "custom_height", 29.7, 1.0, 60.0)
    else:
        width, height, _ = PAPER_SIZES.get(paper_key, PAPER_SIZES["a4"])

    orientation = field_value(form, "orientation", "portrait")
    if orientation not in ("portrait", "landscape"):
        orientation = "portrait"

    return {
        "page": {
            "width": width,
            "height": height,
            "orientation": orientation,
            "margin_top": field_float(form, "margin_top", 2.54, 0.0, 10.0),
            "margin_bottom": field_float(form, "margin_bottom", 2.54, 0.0, 10.0),
            "margin_left": field_float(form, "margin_left", 3.17, 0.0, 10.0),
            "margin_right": field_float(form, "margin_right", 3.17, 0.0, 10.0),
        },
        "chapter_title": {
            "font": field_text(form, "chapter_font", "黑体"),
            "size": field_float(form, "chapter_size", 16.0, 6.0, 72.0),
            "alignment": field_alignment(form, "chapter_alignment", "center"),
            "bold": field_checked(form, "chapter_bold"),
            "page_break": field_checked(form, "chapter_page_break"),
        },
        "section_title": {
            "font": field_text(form, "section_font", "楷体_GB2312"),
            "size": field_float(form, "section_size", 14.0, 6.0, 72.0),
            "alignment": field_alignment(form, "section_alignment", "center"),
            "bold": field_checked(form, "section_bold"),
        },
        "article_title": {
            "number_font": field_text(form, "article_number_font", "Times New Roman"),
            "text_font": field_text(form, "article_text_font", "黑体"),
            "size": field_float(form, "article_size", 10.5, 6.0, 72.0),
            "alignment": field_alignment(form, "article_alignment", "left"),
            "bold": field_checked(form, "article_bold"),
        },
        "paragraph_title": {
            "number_font": field_text(form, "paragraph_number_font", "Times New Roman"),
            "text_font": field_text(form, "paragraph_text_font", "宋体"),
            "size": field_float(form, "paragraph_size", 10.5, 6.0, 72.0),
            "alignment": field_alignment(form, "paragraph_alignment", "left"),
            "bold": field_checked(form, "paragraph_bold"),
        },
    }


class FormatterHandler(BaseHTTPRequestHandler):
    server_version = "WordFormatterWeb/1.1"

    def log_message(self, fmt, *args):
        print("[%s] %s" % (self.log_date_time_string(), fmt % args))

    def do_GET(self):
        if self.path in ("/", "/index.html"):
            self._send_html(PAGE)
            return
        self.send_error(404, "Not found")

    def do_POST(self):
        if self.path != "/format":
            self.send_error(404, "Not found")
            return

        content_length = int(self.headers.get("Content-Length", "0"))
        if content_length <= 0 or content_length > MAX_UPLOAD_BYTES:
            self._send_error_page("文件大小不符合要求，请选择 50 MB 以内的 .docx 文件。")
            return

        content_type = self.headers.get("Content-Type", "")
        if "multipart/form-data" not in content_type:
            self._send_error_page("请求格式不正确，请从网页重新上传文件。")
            return

        try:
            form = cgi.FieldStorage(
                fp=self.rfile,
                headers=self.headers,
                environ={
                    "REQUEST_METHOD": "POST",
                    "CONTENT_TYPE": content_type,
                    "CONTENT_LENGTH": str(content_length),
                },
            )
            upload = form["document"] if "document" in form else None
            if upload is None or not upload.filename:
                self._send_error_page("没有收到 Word 文件，请重新选择。")
                return

            original_name = Path(upload.filename).name
            if not original_name.lower().endswith(".docx"):
                self._send_error_page("仅支持 .docx 文件。")
                return

            config_overrides = build_config_overrides(form)
            output_bytes, output_name = self._format_upload(upload.file, original_name, config_overrides)
            self.send_response(200)
            self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.wordprocessingml.document")
            self.send_header("Content-Length", str(len(output_bytes)))
            self.send_header("Content-Disposition", self._content_disposition(output_name))
            self.end_headers()
            self.wfile.write(output_bytes)
        except Exception as exc:
            self._send_error_page(f"处理失败：{html.escape(str(exc))}")

    def _format_upload(self, file_obj, original_name, config_overrides):
        with tempfile.TemporaryDirectory(prefix="word_formatter_") as temp_dir:
            temp_path = Path(temp_dir)
            input_path = temp_path / original_name
            output_name = f"{input_path.stem}_formatted.docx"
            output_path = temp_path / output_name

            with input_path.open("wb") as handle:
                while True:
                    chunk = file_obj.read(1024 * 1024)
                    if not chunk:
                        break
                    handle.write(chunk)

            format_word_document(str(input_path), str(output_path), config_overrides=config_overrides)
            return output_path.read_bytes(), output_name

    def _send_html(self, body, status=200):
        data = body.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def _send_error_page(self, message):
        safe_message = html.escape(message)
        self._send_html(
            PAGE.replace(
                "等待选择文档",
                safe_message,
            ).replace(
                '<p class="message" id="message">',
                '<p class="message error" id="message">',
            ),
            status=400,
        )

    @staticmethod
    def _content_disposition(filename):
        quoted = quote(filename)
        ascii_name = filename.encode("ascii", "ignore").decode("ascii") or "formatted.docx"
        return f"attachment; filename=\"{ascii_name}\"; filename*=UTF-8''{quoted}"


def open_browser():
    time.sleep(0.7)
    webbrowser.open(f"http://{HOST}:{PORT}/")


def main():
    server = ThreadingHTTPServer((HOST, PORT), FormatterHandler)
    if not os.environ.get("DOC_FORMATTER_NO_AUTO_OPEN"):
        threading.Thread(target=open_browser, daemon=True).start()
    print(f"Word 文档格式化工具已启动: http://{HOST}:{PORT}/")
    print("按 Ctrl+C 停止服务。")
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\n正在停止服务...")
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
