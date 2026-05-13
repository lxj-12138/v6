# -*- coding: utf-8 -*-
import datetime
import html
import json
import logging
import os
import random
import re
import shutil
import sys
import time
import zipfile
import xml.etree.ElementTree as ET
from html.parser import HTMLParser
from logging.handlers import RotatingFileHandler
from urllib.parse import parse_qs, unquote, urlparse

import markdown
import requests
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.shared import Cm, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from PyQt5.QtCore import QThread, pyqtSignal, Qt, QTimer, QRect, QSize, QPoint, QPropertyAnimation, QLibraryInfo
from PyQt5.QtGui import QFont, QPalette, QColor, QTextDocument, QPixmap, QPainter, QIcon, QTextCursor, QTextCharFormat, QTextOption
from PyQt5.QtPrintSupport import QPrinter
from PyQt5.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QTabWidget, QLabel, QLineEdit, QPushButton, QCheckBox, QGridLayout,
    QTextEdit, QFileDialog, QMessageBox, QGroupBox, QListWidget, QListWidgetItem,
    QComboBox, QTextBrowser, QSplitter, QStackedWidget, QScrollArea, QLayout, QFrame,
    QRadioButton, QButtonGroup, QDialog, QDialogButtonBox, QInputDialog, QMenu,
    QGraphicsOpacityEffect, QProgressBar, QSlider, QSizePolicy, QSplitterHandle
)

# 配置日志系统
log_dir = os.path.join(os.path.dirname(__file__), 'logs')
os.makedirs(log_dir, exist_ok=True)

# 配置历史记录目录
history_dir = os.path.join(os.path.dirname(__file__), 'history')
os.makedirs(history_dir, exist_ok=True)
history_index_file = os.path.join(history_dir, 'index.json')

LOG_FILE_PATH = os.path.join(log_dir, 'app.log')
LOG_FILE_MAX_BYTES = 2 * 1024 * 1024
LOG_FILE_BACKUP_COUNT = 5

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s | %(levelname)s | %(threadName)s | %(name)s | %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S',
    handlers=[
        RotatingFileHandler(
            LOG_FILE_PATH,
            maxBytes=LOG_FILE_MAX_BYTES,
            backupCount=LOG_FILE_BACKUP_COUNT,
            encoding='utf-8'
        ),
        logging.StreamHandler()
    ],
    force=True
)

logger = logging.getLogger("market_research_app")

# =========================
# TEXT HELPERS
# =========================

MARKDOWN_EXTENSIONS = ["tables", "fenced_code"]
WORD_COUNT_MIN = 500
WORD_COUNT_MAX = 20000
DEFAULT_REPORT_TITLE = "市场调研报告"
CUSTOM_TEXT_DELIMITER = "、"
BUILTIN_MATERIAL_TEMPLATE_ID = "builtin_material_default"
BUILTIN_SERVICE_TEMPLATE_ID = "builtin_service_default"
SEARCH_SOURCE_CONTENT_MAX_CHARS = 120
SEARCH_SOURCE_COUNT = 15
SEARCH_SOURCE_MIN_WIDTH = 220
DEFAULT_MAX_OUTPUT_TOKENS = 8192
QWEN_HTML_MAX_OUTPUT_TOKENS = 16000
GLM_HTML_MAX_OUTPUT_TOKENS = 32768
GENERIC_HTML_MAX_OUTPUT_TOKENS = 16000
PROCUREMENT_SEARCH_KEYWORDS = (
    "采购 招标 中标 成交 询价 报价 供应商 政府采购 公共资源交易 招标投标"
)
PROCUREMENT_SOURCE_KEYWORDS = (
    "采购", "招标", "投标", "中标", "成交", "询价", "报价", "供应商",
    "政府采购", "公共资源交易", "招采", "招标投标", "电子采购", "采购网",
    "采购公告", "中标公告", "成交公告"
)
BLOCKED_SOURCE_KEYWORDS = (
    "百度百科", "搜狗百科", "360百科", "维基百科", "互动百科", "百科",
    "百度", "baidu.com", "baiducontent.com",
    "baike.baidu.com", "baike.sogou.com", "baike.so.com", "wikipedia.org",
    "wiki.mbalib.com"
)

LIGHT_THEME = {
    "name": "浅色",
    "window_bg": "#eef3f8",
    "panel_bg": "#ffffff",
    "panel_soft": "#fbfdff",
    "panel_muted": "#edf3f8",
    "border": "#d9e4ef",
    "border_strong": "#cbd9e6",
    "text": "#27384a",
    "text_strong": "#102a43",
    "text_muted": "#6b7c8f",
    "primary": "#1769c2",
    "primary_dark": "#0f5fb8",
    "primary_bright": "#0f72d9",
    "accent": "#12a8c8",
    "export": "#0f8b8d",
    "export_dark": "#0b7476",
    "danger": "#e5484d",
    "danger_dark": "#c92a2f",
    # ---- 语义色（源面板 / 内联 HTML 专用） ----
    "source_border": "#e2ebf3",
    "source_title": "#0f5fb8",
    "source_link": "#1769c2",
    "source_meta": "#78909c",
    "source_content": "#37474f",
    "source_heading": "#102a43",
    "source_muted": "#546e7a",
    "status_idle": "#546e7a",
    "scrollbar_bg": "#d9e4ef",
    "result_bg": "#ffffff",
    "input_disabled_bg": "#f2f6fa",
    "chip_bg": "#f7fbff",
    "chip_border": "#bfd1e2",
    "chip_text": "#52616f",
    "toggle_off_bg": "#edf3f8",
    "toggle_off_border": "#cbd9e6",
    "toggle_off_text": "#2f4f6f",
    "cancel_disabled_bg": "#f4c7c9",
    "shadow": "rgba(0,0,0,0.08)",
    "tab_bar_bg": "#dfe8f1",
    "tab_bar_text": "#52616f",
    "tab_bar_hover": "#eaf2fb",
    "btn_disabled_bg": "#d7e0e8",
    "btn_disabled_text": "#8a9bad",
    "secondary_btn_hover_bg": "#e1edf7",
    "secondary_btn_hover_border": "#94b5d8",
    "list_item_hover_bg": "#eef6ff",
    "list_item_selected_bg": "#d8ebff",
    "progress_chunk": "#1976D2",
    "progress_bg": "#f5f9ff",
    "progress_border": "#c8d6e5",
    "text_browser_border": "#d6e2ee",
    "splitter_bg": "#eef3f8",
    "splitter_hover": "#1769c2",
    "primary_gradient_start": "#0f72d9",
    "primary_gradient_end": "#12a8c8",
    "primary_gradient_hover_end": "#0d96b4",
    "preview_bg": "#dde4eb",
    "preview_page_bg": "#ffffff",
    "preview_page_border": "#d6dde5",
    "preview_text": "#263238",
    "preview_heading": "#0d47a1",
    "preview_heading_sub": "#37474f",
    "preview_th_bg": "#eceff1",
    "preview_th_border": "#cfd8dc",
    "preview_td_border": "#cfd8dc",
    "preview_code_bg": "#eceff4",
    "preview_blockquote_border": "#90caf9",
    "preview_blockquote_text": "#455a64",
    "preview_blockquote_bg": "#e3f2fd",
    "status_info": "#1565C0",
    "status_warning": "#e65100",
    "status_error": "#c62828",
    "status_success": "#2e7d32",
}

DARK_THEME = {
    "name": "深色",
    "window_bg": "#1a1d23",
    "panel_bg": "#21242b",
    "panel_soft": "#252830",
    "panel_muted": "#2a2d35",
    "border": "#363940",
    "border_strong": "#444850",
    "text": "#bcc3cd",
    "text_strong": "#e8eaed",
    "text_muted": "#808691",
    "primary": "#4da6ff",
    "primary_dark": "#3d8ce0",
    "primary_bright": "#66b3ff",
    "accent": "#2ec4c9",
    "export": "#2ecc71",
    "export_dark": "#27ae60",
    "danger": "#e5484d",
    "danger_dark": "#c92a2f",
    "source_border": "#363940",
    "source_title": "#66b3ff",
    "source_link": "#4da6ff",
    "source_meta": "#808691",
    "source_content": "#bcc3cd",
    "source_heading": "#e8eaed",
    "source_muted": "#808691",
    "status_idle": "#808691",
    "scrollbar_bg": "#363940",
    "result_bg": "#21242b",
    "input_disabled_bg": "#2a2d35",
    "chip_bg": "#2a2d35",
    "chip_border": "#444850",
    "chip_text": "#bcc3cd",
    "toggle_off_bg": "#363940",
    "toggle_off_border": "#555b68",
    "toggle_off_text": "#c8cdd4",
    "cancel_disabled_bg": "#5a3033",
    "shadow": "rgba(0,0,0,0.3)",
    "tab_bar_bg": "#2a2d35",
    "tab_bar_text": "#808691",
    "tab_bar_hover": "#363940",
    "btn_disabled_bg": "#363940",
    "btn_disabled_text": "#5c6470",
    "secondary_btn_hover_bg": "#444850",
    "secondary_btn_hover_border": "#6b7380",
    "list_item_hover_bg": "#2a3038",
    "list_item_selected_bg": "#1a3a5c",
    "progress_chunk": "#4da6ff",
    "progress_bg": "#2a2d35",
    "progress_border": "#444850",
    "text_browser_border": "#363940",
    "splitter_bg": "#1a1d23",
    "splitter_hover": "#4da6ff",
    "primary_gradient_start": "#66b3ff",
    "primary_gradient_end": "#2ec4c9",
    "primary_gradient_hover_end": "#28a0a5",
    "preview_bg": "#16181d",
    "preview_page_bg": "#21242b",
    "preview_page_border": "#363940",
    "preview_text": "#bcc3cd",
    "preview_heading": "#66b3ff",
    "preview_heading_sub": "#bcc3cd",
    "preview_th_bg": "#2a2d35",
    "preview_th_border": "#444850",
    "preview_td_border": "#444850",
    "preview_code_bg": "#2a2d35",
    "preview_blockquote_border": "#4da6ff",
    "preview_blockquote_text": "#bcc3cd",
    "preview_blockquote_bg": "#1a2a3a",
    "status_info": "#66b3ff",
    "status_warning": "#ff9800",
    "status_error": "#e5484d",
    "status_success": "#4caf50",
}

UI_THEME = dict(LIGHT_THEME)

ERROR_TRANSLATIONS = {
    "401 Client Error: Unauthorized": "401 认证错误：API密钥无效或未授权",
    "403 Client Error: Forbidden": "403 权限错误：访问被拒绝",
    "404 Client Error: Not Found": "404 资源错误：API端点不存在",
    "429 Client Error: Too Many Requests": "429 限流错误：请求过于频繁，请稍后重试",
    "500 Server Error": "500 服务器错误：API服务端异常",
    "502 Bad Gateway": "502 网关错误：API服务暂时不可用",
    "503 Service Unavailable": "503 服务不可用：API服务维护中",
    "504 Gateway Timeout": "504 网关超时：API响应超时",
    "ConnectionError": "网络连接错误：请检查网络连接",
    "Timeout": "请求超时：请检查网络或稍后重试",
    "SSL Error": "SSL证书错误：请检查系统时间或网络设置",
    "Max retries exceeded": "重试次数超限：请检查API配置",
    "for url:": "请求地址：",
    "Client Error": "客户端错误",
    "Server Error": "服务器错误",
    "Unauthorized": "未授权",
    "Forbidden": "禁止访问",
    "Not Found": "未找到",
    "Too Many Requests": "请求过于频繁",
    "Bad Gateway": "网关错误",
    "Service Unavailable": "服务不可用",
    "Gateway Timeout": "网关超时",
}

LOG_EVENT_LABELS = {
    "api_call_start": "开始调用API",
    "api_call_done": "API调用完成",
    "api_call_cancelled": "API调用已取消",
    "api_call_timeout": "API调用超时",
    "api_call_connection_error": "API连接错误",
    "api_call_http_fatal": "API调用致命HTTP错误",
    "api_call_http_retry": "API调用HTTP错误重试",
    "api_call_exception_retry": "API调用异常重试",
    "api_call_failed": "API调用失败",
    "api_response_received": "收到API响应",
    "api_test_requested": "请求测试API连接",
    "api_test_start": "开始测试API连接",
    "api_test_done": "API测试完成",
    "api_test_failed": "API测试失败",
    "api_test_result": "API测试结果",
    "research_start": "开始调研",
    "research_result_ready": "调研结果已生成",
    "research_failed": "调研失败",
    "research_cancel_requested": "请求取消调研",
    "research_cancelled_partial_kept": "调研已取消并保留部分内容",
    "research_cancelled_no_partial": "调研已取消且无可保留内容",
    "research_thread_start": "调研线程启动",
    "research_thread_done": "调研线程完成",
    "research_thread_cancelled": "调研线程已取消",
    "research_thread_failed": "调研线程失败",
    "research_raw_result_ready": "调研原始结果已获取",
    "history_load_done": "历史记录加载完成",
    "history_load_retry_rebuild": "历史记录加载失败后重建索引",
    "history_load_failed": "历史记录加载失败",
    "history_save_queued": "历史记录已加入写入队列",
    "history_snapshot_written": "历史记录已写入磁盘",
    "export_start": "开始导出",
    "export_done": "导出完成",
    "export_failed": "导出失败",
    "background_task_done": "后台任务完成",
    "background_task_failed": "后台任务失败",
    "qt_plugin_path_ready": "Qt平台插件路径已就绪",
    "qt_plugin_path_not_found": "未找到Qt平台插件路径",
}

LOG_FIELD_LABELS = {
    "request_id": "请求ID",
    "base_url": "接口地址",
    "model": "模型",
    "stream": "流式",
    "prompt_chars": "提示词字数",
    "max_tokens": "最大输出Tokens",
    "attempt": "尝试次数",
    "max_retries": "最大重试次数",
    "error": "错误信息",
    "status_code": "状态码",
    "duration_ms": "耗时毫秒",
    "output_chars": "输出字数",
    "task": "任务",
    "success": "成功",
    "target": "调研对象",
    "template": "模板",
    "word_count": "字数设置",
    "supplier_count": "厂家数量",
    "procurement_type": "采购类型",
    "result_chars": "结果字数",
    "partial_chars": "保留字数",
    "source": "来源",
    "count": "数量",
    "export_name": "导出类型",
    "prefix": "导出场景",
    "path": "文件路径",
    "chars": "字数",
    "history_id": "历史记录ID",
}

LOG_VALUE_LABELS = {
    "index": "索引文件",
    "rebuild": "扫描重建",
    "Word": "Word文档",
    "PDF": "PDF文档",
    "True": "是",
    "False": "否",
}


def _log_value(value):
    """将日志字段值规整为单行字符串。"""
    if value is None:
        return "-"
    if isinstance(value, bool):
        return "是" if value else "否"
    text = str(value).replace("\r", " ").replace("\n", " ").strip()
    text = LOG_VALUE_LABELS.get(text, text)
    return text or "-"


def build_log_message(event, **fields):
    """统一构建 key=value 风格日志，提升可读性与检索性。"""
    event_label = LOG_EVENT_LABELS.get(event, event)
    parts = [f"事件={event_label}"]
    for key, value in fields.items():
        if value is None:
            continue
        field_label = LOG_FIELD_LABELS.get(key, key)
        parts.append(f"{field_label}={_log_value(value)}")
    return " | ".join(parts)


def log_event(level, event, **fields):
    logger.log(level, build_log_message(event, **fields))


def new_request_id(prefix="REQ"):
    now = datetime.datetime.now()
    return f"{prefix}-{now.strftime('%Y%m%d%H%M%S')}-{int(now.microsecond / 1000):03d}"


def elapsed_ms(started_at):
    return int((time.perf_counter() - started_at) * 1000)


def translate_error_message(error_msg):
    """将常见英文 API 错误信息翻译为中文提示。"""
    if not isinstance(error_msg, str):
        return str(error_msg)

    translated = error_msg
    for eng, chn in ERROR_TRANSLATIONS.items():
        translated = translated.replace(eng, chn)
    return translated


def render_markdown(md_text):
    """统一 Markdown 渲染扩展，避免页面与导出效果不一致。"""
    return markdown.markdown(md_text or "", extensions=MARKDOWN_EXTENSIONS)


def set_markdown_html(browser, md_text):
    """统一将 Markdown 渲染后写入 QTextBrowser。"""
    browser.setHtml(render_markdown(md_text))


def build_message_html(message, *, color="#c62828", font_size="13px", margin_top="0", align="left", padding="0"):
    """统一构建简单提示类 HTML。"""
    return (
        f"<div style='color:{color}; font-size:{font_size}; margin-top:{margin_top}; "
        f"text-align:{align}; padding:{padding};'>{message}</div>"
    )


def set_message_html(browser, message, **style_kwargs):
    """统一将提示类 HTML 写入 QTextBrowser。"""
    browser.setHtml(build_message_html(message, **style_kwargs))


def clean_search_source_text(text, max_chars=None):
    """清理搜索来源摘要中的标记和多余空白。"""
    value = str(text or "")
    value = re.sub(r"<C\d+>", "", value)
    value = re.sub(r"\s+", " ", value).strip()
    if max_chars and len(value) > max_chars:
        return value[:max_chars].rstrip() + "..."
    return value


def normalize_search_sources(raw_results):
    """将不同搜索接口返回的结果规整为统一来源结构。"""
    if not isinstance(raw_results, list):
        return []

    sources = []
    for original_index, item in enumerate(raw_results):
        if not isinstance(item, dict):
            continue
        title = clean_search_source_text(item.get("title") or item.get("name"))
        link = str(item.get("link") or item.get("url") or "").strip()
        content = clean_search_source_text(item.get("content") or item.get("snippet") or item.get("summary"))
        media = clean_search_source_text(
            item.get("media")
            or item.get("site_name")
            or item.get("siteName")
            or item.get("source")
        )
        publish_date = clean_search_source_text(item.get("publish_date") or item.get("date"))
        refer = clean_search_source_text(item.get("refer") or item.get("ref") or item.get("reference"))

        if not (title or link or content):
            continue
        if is_blocked_search_source(title, link, content, media):
            continue
        sources.append({
            "title": title or link or "未命名来源",
            "link": link,
            "content": content,
            "media": media,
            "publish_date": publish_date,
            "refer": refer,
            "_score": score_procurement_source(title, link, content, media),
            "_index": original_index,
        })
    sources.sort(key=lambda source: (-source.get("_score", 0), source.get("_index", 0)))
    for source in sources:
        source.pop("_score", None)
        source.pop("_index", None)
    return sources[:SEARCH_SOURCE_COUNT]


def is_blocked_search_source(title, link, content, media):
    """过滤百科、科普类和明显不适合作为采购溯源的来源。"""
    haystack = f"{title} {link} {content} {media}".lower()
    return any(keyword.lower() in haystack for keyword in BLOCKED_SOURCE_KEYWORDS)


def score_procurement_source(title, link, content, media):
    """粗略判断来源是否贴近采购/招投标场景，用于展示排序。"""
    haystack = f"{title} {link} {content} {media}".lower()
    score = 0
    for keyword in PROCUREMENT_SOURCE_KEYWORDS:
        if keyword.lower() in haystack:
            score += 2
    official_hints = (
        "ccgp.gov.cn", "ggzy", "cebpubservice", "chinabidding", "bidcenter",
        "bidding", "zbytb", "采购与招标网", "公共资源"
    )
    for hint in official_hints:
        if hint.lower() in haystack:
            score += 4
    return score


def build_sources_prompt_block(sources):
    """构建可注入给模型的结构化来源片段。"""
    if not sources:
        return ""

    lines = [
        "## 已获取的结构化搜索来源",
        "以下来源来自搜索接口，请优先基于这些公开来源撰写报告；无法由来源核验的信息必须写“未检索到公开信息”。",
    ]
    for idx, source in enumerate(sources, 1):
        parts = [f"[来源{idx}] {source.get('title') or '未命名来源'}"]
        if source.get("media"):
            parts.append(f"媒体/站点：{source['media']}")
        if source.get("publish_date"):
            parts.append(f"发布日期：{source['publish_date']}")
        if source.get("link"):
            parts.append(f"链接：{source['link']}")
        if source.get("content"):
            parts.append(f"摘要：{clean_search_source_text(source['content'], SEARCH_SOURCE_CONTENT_MAX_CHARS)}")
        lines.append("\n".join(parts))
    return "\n\n".join(lines)


def build_procurement_search_instruction(search_query):
    """给联网模型的检索导向，降低科普/百科类来源占比。"""
    query = clean_search_source_text(search_query, 160)
    if not query:
        return ""
    return (
        "## 联网搜索指令\n"
        f"- 本次检索关键词：{query}\n"
        "- 优先检索采购和招投标来源，包括中国政府采购网、各地政府采购网、全国/地方公共资源交易平台、"
        "- 中国招标投标公共服务平台、国央企电子招采平台、采购公告、中标公告、成交公告、询价和报价信息。\n"
        "- 禁止引用或展示百度及百度旗下页面，包括百度搜索结果、百度百科、百度知道、百度文库等；同时排除搜狗百科、360百科、维基百科等百科/科普类页面；不要采用泛产品介绍或营销软文。\n"
        "- 只有采购来源不足时，才可用供应商官网补充参数和联系方式。\n"
        "- 报告中的供应商、报价、资质、业绩和成交信息必须以采购/招投标公告或供应商官网等可核验来源为准。"
    )


def build_sources_markdown(sources):
    """构建历史详情中展示搜索来源的 Markdown。"""
    if not sources:
        return ""
    lines = ["## 搜索来源"]
    for idx, source in enumerate(sources, 1):
        title = source.get("title") or "未命名来源"
        link = source.get("link") or ""
        meta = " / ".join(
            value for value in (source.get("media"), source.get("publish_date"), source.get("refer")) if value
        )
        line = f"{idx}. [{title}]({link})" if link else f"{idx}. {title}"
        if meta:
            line += f"  \n   {meta}"
        content = clean_search_source_text(source.get("content"), SEARCH_SOURCE_CONTENT_MAX_CHARS)
        if content:
            line += f"  \n   {content}"
        lines.append(line)
    return "\n\n".join(lines)


def build_sources_html(sources, *, status_message=None):
    """构建左侧搜索来源面板 HTML。"""
    t = UI_THEME
    if status_message:
        return build_message_html(
            html.escape(status_message),
            color=t["source_muted"],
            padding="16px",
            align="left"
        )

    if not sources:
        return build_message_html(
            "暂无结构化搜索来源。若模型或接口返回来源信息，将自动展示在这里。",
            color=t["source_meta"],
            padding="16px",
            align="left"
        )

    cards = []
    for idx, source in enumerate(sources, 1):
        title = html.escape(source.get("title") or "未命名来源")
        link = html.escape(source.get("link") or "")
        content = html.escape(clean_search_source_text(source.get("content"), SEARCH_SOURCE_CONTENT_MAX_CHARS))
        meta_items = [
            html.escape(value)
            for value in (source.get("media"), source.get("publish_date"), source.get("refer"))
            if value
        ]
        meta = " · ".join(meta_items)
        meta_html = f"<div style='color:{t['source_meta']}; font-size:12px; margin-top:4px;'>{meta}</div>" if meta else ""
        title_html = (
            f"<a href='{link}' style='color:{t['source_link']}; text-decoration:none; font-weight:bold;'>{idx}. {title}</a>"
            if link else
            f"<span style='color:{t['source_heading']}; font-weight:bold;'>{idx}. {title}</span>"
        )
        content_html = (
            f"<div style='color:{t['source_content']}; line-height:1.45; margin-top:6px;'>{content}</div>"
            if content else ""
        )
        cards.append(
            f"<div style='border-bottom:1px solid {t['source_border']}; padding:8px 2px 10px 2px;'>"
            f"<div style='font-size:13px;'>{title_html}</div>"
            f"{meta_html}"
            f"{content_html}"
            "</div>"
        )

    return (
        "<html><body style='font-family:Microsoft YaHei, SimHei, Arial; font-size:13px; "
        f"background-color:{t['result_bg']};'>"
        f"<div style='color:{t['source_title']}; font-weight:bold;'>搜索来源</div>"
        f"<div style='color:{t['source_meta']}; font-size:12px; margin:3px 0 8px 0;'>点击蓝色标题打开来源链接</div>"
        + "".join(cards)
        + "</body></html>"
    )


def apply_inline_tag_style(html, tag_name, style):
    """给指定 HTML 标签补充行内样式，提升 QTextBrowser 的样式兼容性。"""
    pattern = re.compile(rf"<{tag_name}(\s+[^>]*)?>", re.IGNORECASE)

    def _repl(match):
        attrs = match.group(1) or ""
        style_match = re.search(r"""style\s*=\s*(["'])(.*?)\1""", attrs, re.IGNORECASE)
        if style_match:
            quote = style_match.group(1)
            existing_style = style_match.group(2).strip()
            if existing_style and not existing_style.endswith(";"):
                existing_style += ";"
            merged_style = f"{existing_style} {style}".strip()
            attrs = (
                attrs[:style_match.start()]
                + f' style={quote}{merged_style}{quote}'
                + attrs[style_match.end():]
            )
        else:
            attrs = f'{attrs} style="{style}"'
        return f"<{tag_name}{attrs}>"

    return pattern.sub(_repl, html)


def replace_heading_tags_for_preview(html, heading_styles):
    """将 h1-h4 转为普通块元素，避免 QTextBrowser 的标题默认样式干扰缩放。"""
    pattern = re.compile(r"<h([1-4])(\s+[^>]*)?>(.*?)</h\1>", re.IGNORECASE | re.DOTALL)

    def _repl(match):
        level = int(match.group(1))
        attrs = match.group(2) or ""
        inner_html = match.group(3)
        style = heading_styles.get(level, "")
        style_attr = f' style="{style}"' if style else ""
        return f"<div{attrs}{style_attr}>{inner_html}</div>"

    return pattern.sub(_repl, html)


def split_text_items(text, delimiter):
    """按指定分隔符拆分文本并清理空白项。"""
    source = (text or "").strip()
    if isinstance(delimiter, (list, tuple, set)):
        pattern = "|".join(re.escape(part) for part in delimiter if part)
        parts = re.split(pattern, source) if pattern else [source]
    else:
        parts = source.split(delimiter)
    return [part.strip() for part in parts if part.strip()]


def join_text_items(items, delimiter):
    """按指定分隔符合并文本项。"""
    return delimiter.join(item.strip() for item in items if item and item.strip())


def append_text_item(text, item, delimiter, *, split_delimiters=None):
    """向分隔文本末尾追加一项。"""
    items = split_text_items(text, split_delimiters or delimiter)
    value = (item or "").strip()
    if value:
        items.append(value)
    return join_text_items(items, delimiter)


def toggle_text_item(text, item, delimiter, checked, *, split_delimiters=None):
    """在分隔文本中增删一项。"""
    items = split_text_items(text, split_delimiters or delimiter)
    value = (item or "").strip()
    if not value:
        return join_text_items(items, delimiter)
    if checked and value not in items:
        items.append(value)
    elif not checked and value in items:
        items.remove(value)
    return join_text_items(items, delimiter)


def build_export_html(md_text):
    """构建 PDF 导出使用的统一 HTML 模板。"""
    html_body = render_markdown(md_text)
    return """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body {
    font-family: "Microsoft YaHei", "SimHei", Arial, sans-serif;
    font-size: 11pt;
    line-height: 1.7;
    color: #2c3e50;
    margin: 0;
    padding: 0;
  }
  h1 {
    color: #1565C0;
    font-size: 18pt;
    border-bottom: 2px solid #1976D2;
    padding-bottom: 6px;
    margin-top: 16px;
  }
  h2 {
    color: #1976D2;
    font-size: 14pt;
    border-bottom: 1px solid #c8d6e5;
    padding-bottom: 4px;
    margin-top: 14px;
  }
  h3 {
    color: #0d47a1;
    font-size: 12pt;
    margin-top: 12px;
  }
  h4 {
    color: #37474f;
    font-size: 11pt;
  }
  p { margin: 6px 0; }
  ul, ol { margin: 6px 0 6px 22px; }
  li { margin: 3px 0; }
  strong { font-weight: bold; color: #1a237e; }
  em { font-style: italic; color: #37474f; }
  hr {
    border: none;
    border-top: 1px solid #c8d6e5;
    margin: 14px 0;
  }
  table {
    border-collapse: collapse;
    width: 100%;
    margin: 10px 0;
  }
  th, td {
    border: 1px solid #c8d6e5;
    padding: 7px 10px;
    text-align: left;
  }
  th {
    background-color: #e3f2fd;
    color: #1565C0;
    font-weight: bold;
  }
  tr:nth-child(even) { background-color: #f5f9ff; }
  code {
    background-color: #f0f4f8;
    padding: 2px 5px;
    border-radius: 3px;
    font-size: 10pt;
    font-family: Consolas, monospace;
  }
  blockquote {
    border-left: 4px solid #1976D2;
    margin: 8px 0 8px 4px;
    padding: 4px 12px;
    background-color: #e3f2fd;
    color: #37474f;
  }
</style>
</head>
<body>
""" + html_body + """
</body>
</html>"""


def validate_word_count_input(text):
    """校验目标字数格式，支持单个整数或区间。"""
    t = (text or "").strip()
    if re.match(r'^\d+$', t):
        value = int(t)
        return WORD_COUNT_MIN <= value <= WORD_COUNT_MAX
    if re.match(r'^(\d+)-(\d+)$', t):
        lo, hi = map(int, t.split('-'))
        return lo < hi and WORD_COUNT_MIN <= lo and hi <= WORD_COUNT_MAX
    return False


def build_report_default_name(target, extension, timestamp=None):
    """统一构建报告导出的默认文件名。"""
    target = (target or "").strip()
    ts = timestamp or datetime.datetime.now().strftime("%Y%m%d_%H%M")
    prefix = f"{target}{DEFAULT_REPORT_TITLE}" if target else DEFAULT_REPORT_TITLE
    return f"{prefix}_{ts}.{extension.lstrip('.')}"


def choose_export_file(parent, title, target, extension, file_filter):
    """统一打开导出文件选择对话框。"""
    default_name = build_report_default_name(target, extension)
    path, _ = QFileDialog.getSaveFileName(parent, title, default_name, file_filter)
    return path


def export_markdown_to_word(md_text, file_path):
    """将 Markdown 文本导出为 Word。"""
    report_title = DEFAULT_REPORT_TITLE
    blocks = ReportFormatter.parse_blocks(md_text)
    if blocks and blocks[0]["type"] == "heading" and blocks[0]["level"] == 1:
        report_title = ReportFormatter.strip_markdown(blocks[0]["text"]) or DEFAULT_REPORT_TITLE
    WordExporter.export(md_text, file_path, report_title)


def export_markdown_to_pdf(md_text, file_path):
    """将 Markdown 文本按统一样式导出为 PDF。"""
    styled_html = build_export_html(md_text)
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(file_path)
    printer.setPageSize(QPrinter.A4)
    printer.setPageMargins(20, 20, 20, 20, QPrinter.Millimeter)
    doc = QTextDocument()
    doc.setHtml(styled_html)
    doc.print_(printer)


def _clear_document_body(document):
    body = document._element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def _parse_inline_style(style_text):
    styles = {}
    for part in str(style_text or "").split(";"):
        if ":" not in part:
            continue
        key, value = part.split(":", 1)
        styles[key.strip().lower()] = value.strip()
    return styles


def _css_length_to_pt(value):
    text = str(value or "").strip().lower()
    match = re.match(r"(-?[\d.]+)\s*(pt|px|cm|mm|in|ch|em)?", text)
    if not match:
        return None
    number = float(match.group(1))
    unit = match.group(2) or "pt"
    if unit == "pt":
        return number
    if unit == "px":
        return number * 72 / 96
    if unit == "cm":
        return number * 72 / 2.54
    if unit == "mm":
        return number * 72 / 25.4
    if unit == "in":
        return number * 72
    if unit in ("ch", "em"):
        return number * 12
    return number


def _css_color_to_qcolor(value):
    text = str(value or "").strip()
    if not text or text.lower() in {"inherit", "initial", "transparent", "none", "auto"}:
        return None
    named = {
        "black": "#000000",
        "white": "#ffffff",
        "red": "#ff0000",
        "blue": "#0000ff",
        "green": "#008000",
        "yellow": "#ffff00",
        "gray": "#808080",
        "grey": "#808080",
    }
    text = named.get(text.lower(), text)
    if re.fullmatch(r"#[0-9a-fA-F]{3}", text):
        text = "#" + "".join(ch * 2 for ch in text[1:])
    if re.fullmatch(r"#[0-9a-fA-F]{6}", text):
        return QColor(text)
    rgb_match = re.fullmatch(r"rgba?\(([^)]+)\)", text, flags=re.IGNORECASE)
    if rgb_match:
        parts = [part.strip() for part in rgb_match.group(1).split(",")]
        if len(parts) >= 3:
            try:
                return QColor(
                    max(0, min(255, int(float(parts[0])))),
                    max(0, min(255, int(float(parts[1])))),
                    max(0, min(255, int(float(parts[2])))),
                )
            except ValueError:
                return None
    return None


def _css_color_to_hex(value):
    color = _css_color_to_qcolor(value)
    return color.name() if color and color.isValid() else None


def _set_word_cell_shading(word_cell, fill_hex):
    fill = str(fill_hex or "").strip().lstrip("#")
    if not re.fullmatch(r"[0-9a-fA-F]{6}", fill):
        return
    tc_pr = word_cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill.upper())


class HtmlToWordWriter(HTMLParser):
    def __init__(self, document):
        super().__init__(convert_charrefs=True)
        self.document = document
        self.current_paragraph = None
        self.char_styles = [{"bold": False, "italic": False, "underline": False, "font_size": None, "font_name": None}]
        self.ignore_depth = 0
        self.in_table = False
        self.table_rows = []
        self.current_row = None
        self.current_cell = None
        self.block_stack = []

    def handle_starttag(self, tag, attrs):
        tag = tag.lower()
        attrs = dict(attrs or [])
        if tag in ("head", "style", "script"):
            self.ignore_depth += 1
            return
        if self.ignore_depth:
            return
        if tag == "br":
            self._add_text("\n")
            return
        if tag == "table":
            self.in_table = True
            self.table_rows = []
            return
        if tag == "tr" and self.in_table:
            self.current_row = []
            return
        if tag in ("td", "th") and self.in_table:
            style = _parse_inline_style(attrs.get("style", ""))
            self.current_cell = {
                "text": [],
                "colspan": self._safe_int(attrs.get("colspan"), 1),
                "rowspan": self._safe_int(attrs.get("rowspan"), 1),
                "header": tag == "th",
                "styles": style,
            }
            return

        style = _parse_inline_style(attrs.get("style", ""))
        if tag in ("p", "div", "center") or re.fullmatch(r"h[1-6]", tag):
            if tag == "div" and "page-break" in attrs.get("class", ""):
                self.document.add_page_break()
                return
            if not self.in_table:
                self.current_paragraph = self.document.add_paragraph()
                self._apply_paragraph_style(self.current_paragraph, tag, style)
                block_style = self._char_style_from_css(self.char_styles[-1], style, tag)
                self.char_styles.append(block_style)
                pushed_char_style = True
                if re.fullmatch(r"h[1-6]", tag):
                    heading_style = dict(block_style)
                    heading_style["bold"] = True
                    heading_style["font_name"] = "黑体"
                    level = int(tag[1])
                    heading_style["font_size"] = 18 if level == 1 else 15 if level == 2 else 13
                    self.char_styles[-1] = heading_style
                self.block_stack.append((tag, pushed_char_style))
            return

        current = self._char_style_from_css(self.char_styles[-1], style, tag)
        if tag in ("b", "strong"):
            current["bold"] = True
        if tag in ("i", "em"):
            current["italic"] = True
        if tag == "u":
            current["underline"] = True
        self.char_styles.append(current)

    def handle_endtag(self, tag):
        tag = tag.lower()
        if tag in ("head", "style", "script") and self.ignore_depth:
            self.ignore_depth -= 1
            return
        if self.ignore_depth:
            return
        if tag in ("td", "th") and self.in_table:
            if self.current_row is not None and self.current_cell is not None:
                self.current_cell["text"] = "".join(self.current_cell["text"]).strip()
                self.current_row.append(self.current_cell)
            self.current_cell = None
            return
        if tag == "tr" and self.in_table:
            if self.current_row is not None:
                self.table_rows.append(self.current_row)
            self.current_row = None
            return
        if tag == "table" and self.in_table:
            self._flush_table()
            self.in_table = False
            self.table_rows = []
            return
        if tag in ("p", "div", "center") or re.fullmatch(r"h[1-6]", tag):
            self.current_paragraph = None
            if self.block_stack:
                _, pushed_char_style = self.block_stack.pop()
                if pushed_char_style and len(self.char_styles) > 1:
                    self.char_styles.pop()
            return
        if len(self.char_styles) > 1:
            self.char_styles.pop()

    def handle_data(self, data):
        if self.ignore_depth or not data:
            return
        self._add_text(data)

    def _add_text(self, data):
        if self.current_cell is not None:
            self.current_cell["text"].append(data)
            return
        if not data.strip() and "\n" not in data:
            return
        if self.current_paragraph is None:
            self.current_paragraph = self.document.add_paragraph()
        run = self.current_paragraph.add_run(data)
        self._apply_run_style(run, self.char_styles[-1])

    def _apply_run_style(self, run, styles):
        run.bold = bool(styles.get("bold"))
        run.italic = bool(styles.get("italic"))
        run.underline = bool(styles.get("underline"))
        font_name = styles.get("font_name")
        if font_name:
            run.font.name = font_name
            WordExporter.apply_east_asia_font(run, font_name)
        font_size = styles.get("font_size")
        if font_size:
            run.font.size = Pt(max(6, min(36, font_size)))
        font_color = styles.get("color")
        if font_color and font_color.isValid():
            run.font.color.rgb = RGBColor(font_color.red(), font_color.green(), font_color.blue())
        highlight = styles.get("highlight")
        if highlight and highlight.lower() in {"#ffff00", "#fff2cc", "yellow"}:
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW

    def _char_style_from_css(self, base_styles, css_styles, tag):
        current = dict(base_styles)
        if "font-size" in css_styles:
            current["font_size"] = _css_length_to_pt(css_styles.get("font-size"))
        if "font-family" in css_styles:
            current["font_name"] = css_styles.get("font-family").split(",")[0].strip("'\" ")
        font_weight = css_styles.get("font-weight", "").lower()
        if font_weight in {"bold", "bolder", "600", "700", "800", "900"}:
            current["bold"] = True
        font_style = css_styles.get("font-style", "").lower()
        if font_style == "italic":
            current["italic"] = True
        text_decoration = css_styles.get("text-decoration", "").lower()
        if "underline" in text_decoration:
            current["underline"] = True
        color = _css_color_to_qcolor(css_styles.get("color"))
        if color and color.isValid():
            current["color"] = color
        bg = _css_color_to_hex(css_styles.get("background-color") or css_styles.get("background"))
        if bg:
            current["highlight"] = bg
        return current

    def _apply_paragraph_style(self, paragraph, tag, styles):
        if tag == "center":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        align = styles.get("text-align", "").lower()
        if align == "center":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif align == "right":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif align == "justify":
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if "text-indent" in styles:
            pt = _css_length_to_pt(styles.get("text-indent"))
            if pt and pt > 0:
                paragraph.paragraph_format.first_line_indent = Pt(pt)
        if "margin-top" in styles:
            pt = _css_length_to_pt(styles.get("margin-top"))
            if pt is not None:
                paragraph.paragraph_format.space_before = Pt(max(0, pt))
        if "margin-bottom" in styles:
            pt = _css_length_to_pt(styles.get("margin-bottom"))
            if pt is not None:
                paragraph.paragraph_format.space_after = Pt(max(0, pt))
        line_height = styles.get("line-height")
        if line_height:
            if re.fullmatch(r"[\d.]+", line_height.strip()):
                paragraph.paragraph_format.line_spacing = float(line_height)
            else:
                pt = _css_length_to_pt(line_height)
                if pt:
                    paragraph.paragraph_format.line_spacing = Pt(pt)
        if re.fullmatch(r"h[1-6]", tag):
            paragraph.paragraph_format.first_line_indent = None
            paragraph.paragraph_format.space_before = Pt(8)
            paragraph.paragraph_format.space_after = Pt(6)

    def _flush_table(self):
        rows = [row for row in self.table_rows if row]
        if not rows:
            return
        col_count = max(sum(max(1, cell.get("colspan", 1)) for cell in row) for row in rows)
        table = self.document.add_table(rows=len(rows), cols=max(1, col_count))
        try:
            table.style = "Table Grid"
        except KeyError:
            pass
        occupied = [[False] * col_count for _ in rows]
        for r_idx, row in enumerate(rows):
            c_idx = 0
            for cell_data in row:
                while c_idx < col_count and occupied[r_idx][c_idx]:
                    c_idx += 1
                if c_idx >= col_count:
                    break
                colspan = max(1, cell_data.get("colspan", 1))
                rowspan = max(1, cell_data.get("rowspan", 1))
                word_cell = table.cell(r_idx, c_idx)
                end_r = min(len(rows) - 1, r_idx + rowspan - 1)
                end_c = min(col_count - 1, c_idx + colspan - 1)
                if end_r != r_idx or end_c != c_idx:
                    try:
                        word_cell = word_cell.merge(table.cell(end_r, end_c))
                    except Exception:
                        word_cell = table.cell(r_idx, c_idx)
                word_cell.text = cell_data.get("text", "")
                cell_styles = cell_data.get("styles") or {}
                bg = _css_color_to_hex(cell_styles.get("background-color") or cell_styles.get("background"))
                if bg:
                    _set_word_cell_shading(word_cell, bg)
                for rr in range(r_idx, end_r + 1):
                    for cc in range(c_idx, end_c + 1):
                        occupied[rr][cc] = True
                if word_cell.paragraphs:
                    align = str(cell_styles.get("text-align") or "").lower()
                    if align == "center" or cell_data.get("header") or r_idx == 0:
                        word_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                    elif align == "right":
                        word_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    elif align == "justify":
                        word_cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                if word_cell.paragraphs and word_cell.paragraphs[0].runs:
                    run = word_cell.paragraphs[0].runs[0]
                    font_name = "黑体" if cell_data.get("header") or r_idx == 0 else "宋体"
                    if cell_styles.get("font-family"):
                        font_name = cell_styles.get("font-family").split(",")[0].strip("'\" ")
                    font_size = _css_length_to_pt(cell_styles.get("font-size")) or 10.5
                    is_bold = cell_data.get("header") or r_idx == 0 or str(cell_styles.get("font-weight", "")).lower() in {"bold", "bolder", "600", "700", "800", "900"}
                    WordExporter.set_run_font(run, font_name=font_name, font_size=max(6, min(36, font_size)), bold=is_bold)
                    color = _css_color_to_qcolor(cell_styles.get("color"))
                    if color and color.isValid():
                        run.font.color.rgb = RGBColor(color.red(), color.green(), color.blue())
                c_idx = end_c + 1
        self.document.add_paragraph()

    @staticmethod
    def _safe_int(value, default):
        try:
            return max(1, int(value))
        except Exception:
            return default


def export_html_to_word(html_content, file_path, template_path=None, template_html=None):
    document = Document(template_path) if template_path and os.path.exists(template_path) else Document()
    if template_html is None and template_path and os.path.exists(template_path):
        template_html = read_docx_template_as_html(template_path) or ""
    _clear_document_body(document)
    WordExporter.configure_document(document)
    parser = HtmlToWordWriter(document)
    parser.feed(normalize_template_html_content(html_content, template_html or ""))
    parser.close()
    document.save(file_path)


def export_html_to_pdf(html_content, file_path):
    styled_html = normalize_template_html_content(html_content)
    printer = QPrinter(QPrinter.HighResolution)
    printer.setOutputFormat(QPrinter.PdfFormat)
    printer.setOutputFileName(file_path)
    printer.setPageSize(QPrinter.A4)
    printer.setPageMargins(20, 20, 20, 20, QPrinter.Millimeter)
    doc = QTextDocument()
    doc.setHtml(styled_html)
    doc.print_(printer)


# 设置 QT 平台插件路径
def _resolve_qt_platform_plugin_path():
    """优先使用 Qt 官方提供的插件目录，其次回退到项目 venv 路径。"""
    candidates = []

    qt_plugins = QLibraryInfo.location(QLibraryInfo.PluginsPath)
    if qt_plugins:
        candidates.append(os.path.join(qt_plugins, "platforms"))
        candidates.append(qt_plugins)

    candidates.append(
        os.path.join('venv', 'Lib', 'site-packages', 'PyQt5', 'Qt5', 'plugins', 'platforms')
    )

    seen = set()
    for candidate in candidates:
        norm = os.path.normpath(candidate)
        if norm in seen:
            continue
        seen.add(norm)
        if os.path.isdir(norm):
            return norm
    return None


_qt_platform_plugin_path = _resolve_qt_platform_plugin_path()
if _qt_platform_plugin_path:
    os.environ['QT_QPA_PLATFORM_PLUGIN_PATH'] = _qt_platform_plugin_path
    log_event(
        logging.INFO,
        "qt_plugin_path_ready",
        path=_qt_platform_plugin_path
    )
else:
    log_event(
        logging.WARNING,
        "qt_plugin_path_not_found"
    )

# =========================
# FLOW LAYOUT
# =========================

class FlowLayout(QLayout):
    """自动换行的流式布局，用于标签云 / 胶囊按钮区域。"""

    def __init__(self, parent=None, h_spacing=6, v_spacing=6):
        super().__init__(parent)
        self._items = []
        self._h_spacing = h_spacing
        self._v_spacing = v_spacing

    def addItem(self, item):
        self._items.append(item)

    def count(self):
        return len(self._items)

    def itemAt(self, index):
        if 0 <= index < len(self._items):
            return self._items[index]
        return None

    def takeAt(self, index):
        if 0 <= index < len(self._items):
            return self._items.pop(index)
        return None

    def expandingDirections(self):
        return Qt.Orientations(Qt.Orientation(0))

    def hasHeightForWidth(self):
        return True

    def heightForWidth(self, width):
        return self._do_layout(QRect(0, 0, width, 0), True)

    def setGeometry(self, rect):
        super().setGeometry(rect)
        self._do_layout(rect, False)

    def sizeHint(self):
        return self.minimumSize()

    def minimumSize(self):
        size = QSize()
        for item in self._items:
            size = size.expandedTo(item.minimumSize())
        m = self.contentsMargins()
        return size + QSize(m.left() + m.right(), m.top() + m.bottom())

    def _do_layout(self, rect, test_only):
        m = self.contentsMargins()
        eff = rect.adjusted(m.left(), m.top(), -m.right(), -m.bottom())
        x, y, line_h = eff.x(), eff.y(), 0
        for item in self._items:
            w = item.sizeHint().width() + self._h_spacing
            if x + w - self._h_spacing > eff.right() and line_h > 0:
                x = eff.x()
                y += line_h + self._v_spacing
                line_h = 0
            if not test_only:
                item.setGeometry(QRect(QPoint(x, y), item.sizeHint()))
            x += w
            line_h = max(line_h, item.sizeHint().height())
        return y + line_h - eff.y()


# =========================
# LLM CLIENT
# =========================

class CancelledError(Exception):
    """Raised when an in-flight research request is cancelled by the user."""


class BaseLLMAdapter:
    """大模型适配器基类，统一主流程调用入口。"""

    def chat(self, prompt, stream=False, callback=None, cancel_checker=None, request_id=None, use_search=False, temperature=0.7, source_callback=None, max_tokens=None):
        raise NotImplementedError

    def close(self):
        pass


class OpenAICompatibleLLMAdapter(BaseLLMAdapter):
    """OpenAI Chat Completions 兼容大模型适配器。"""

    MAX_RETRIES = 3
    RETRY_DELAY = 2
    RETRY_MAX_DELAY = 60
    REQUEST_TIMEOUT = (10, 30)

    def __init__(self, api_key, base_url, model_name):
        self.api_key = api_key
        self.base_url = base_url.rstrip("/")
        self.model_name = model_name
        self.session = requests.Session()
        self.session.headers.update({
            "Content-Type": "application/json",
            "User-Agent": "AI-Market-Research/5.0"
        })

    def close(self):
        self.session.close()

    def _request_url(self):
        return f"{self.base_url}/chat/completions"

    def _request_headers(self):
        return {
            "Authorization": f"Bearer {self.api_key}"
        }

    def _build_payload(self, prompt, stream, use_search=False, temperature=0.7, max_tokens=None):
        payload = {
            "model": self.model_name,
            "messages": [
                {
                    "role": "user",
                    "content": prompt
                }
            ],
            "temperature": temperature,
            "max_tokens": max_tokens or DEFAULT_MAX_OUTPUT_TOKENS,
            "stream": stream
        }
        
        # 其他可能支持 OpenAI 兼容工具参数的模型
        if use_search:
            model_lower = self.model_name.lower()
            if "ernie" in model_lower or "文心" in self.model_name:
                payload["tools"] = [{
                    "type": "web_search",
                    "web_search": {
                        "enable": True,
                        "top_k": 5
                    }
                }]
            
        return payload

    def _build_chat_payload(self, prompt, stream, use_search=False, temperature=0.7, max_tokens=None):
        return self._build_payload(prompt, stream, use_search, temperature, max_tokens)

    def _normal_chat_payload(self, payload, cancel_checker=None, source_callback=None):
        return self._normal_chat(payload, cancel_checker)

    def _stream_chat_payload(self, payload, callback, cancel_checker=None, source_callback=None):
        return self._stream_chat(payload, callback, cancel_checker)

    def _request(self, payload, *, stream=False, cancel_checker=None):
        if cancel_checker and cancel_checker():
            raise CancelledError("调研已被取消")
        response = self.session.post(
            self._request_url(),
            headers=self._request_headers(),
            json=payload,
            stream=stream,
            timeout=self.REQUEST_TIMEOUT
        )
        response.raise_for_status()
        if cancel_checker and cancel_checker():
            response.close()
            raise CancelledError("调研已被取消")
        return response

    def chat(self, prompt, stream=False, callback=None, cancel_checker=None, request_id=None, use_search=False, temperature=0.7, source_callback=None, max_tokens=None):
        started_at = time.perf_counter()
        max_tokens = max_tokens or DEFAULT_MAX_OUTPUT_TOKENS
        log_event(
            logging.INFO,
            "api_call_start",
            request_id=request_id,
            base_url=self.base_url,
            model=self.model_name,
            stream=stream,
            prompt_chars=len(prompt or ""),
            max_tokens=max_tokens,
            use_search=use_search,
            temperature=temperature
        )
        payload = self._build_chat_payload(prompt, stream, use_search, temperature, max_tokens)

        last_error = None
        for attempt in range(self.MAX_RETRIES):
            retry_status_code = None
            retry_after = None
            try:
                if stream:
                    result = self._stream_chat_payload(payload, callback, cancel_checker, source_callback)
                else:
                    result = self._normal_chat_payload(payload, cancel_checker, source_callback)
                log_event(
                    logging.INFO,
                    "api_call_done",
                    request_id=request_id,
                    model=self.model_name,
                    stream=stream,
                    attempt=attempt + 1,
                    duration_ms=elapsed_ms(started_at),
                    output_chars=len(result or "")
                )
                return result
            except CancelledError:
                log_event(
                    logging.INFO,
                    "api_call_cancelled",
                    request_id=request_id,
                    model=self.model_name,
                    attempt=attempt + 1,
                    duration_ms=elapsed_ms(started_at)
                )
                raise
            except requests.exceptions.Timeout as e:
                last_error = e
                log_event(
                    logging.WARNING,
                    "api_call_timeout",
                    request_id=request_id,
                    model=self.model_name,
                    attempt=attempt + 1,
                    max_retries=self.MAX_RETRIES,
                    error=e
                )
            except requests.exceptions.ConnectionError as e:
                last_error = e
                log_event(
                    logging.WARNING,
                    "api_call_connection_error",
                    request_id=request_id,
                    model=self.model_name,
                    attempt=attempt + 1,
                    max_retries=self.MAX_RETRIES,
                    error=e
                )
            except requests.exceptions.HTTPError as e:
                if e.response.status_code in (401, 403, 404):
                    logger.error(
                        build_log_message(
                            "api_call_http_fatal",
                            request_id=request_id,
                            model=self.model_name,
                            status_code=e.response.status_code,
                            error=e,
                            duration_ms=elapsed_ms(started_at)
                        ),
                        exc_info=True
                    )
                    raise
                last_error = e
                retry_status_code = getattr(e.response, "status_code", None)
                retry_after = None
                if retry_status_code == 429:
                    ra = e.response.headers.get("Retry-After")
                    if ra:
                        try:
                            retry_after = int(ra)
                        except ValueError:
                            retry_after = None
                log_event(
                    logging.WARNING,
                    "api_call_http_retry",
                    request_id=request_id,
                    model=self.model_name,
                    attempt=attempt + 1,
                    max_retries=self.MAX_RETRIES,
                    status_code=retry_status_code,
                    error=e
                )
            except Exception as e:
                if cancel_checker and cancel_checker():
                    raise CancelledError("research cancelled") from e
                last_error = e
                logger.warning(
                    build_log_message(
                        "api_call_exception_retry",
                        request_id=request_id,
                        model=self.model_name,
                        attempt=attempt + 1,
                        max_retries=self.MAX_RETRIES,
                        error=e
                    ),
                    exc_info=True
                )

            if attempt < self.MAX_RETRIES - 1:
                delay = self._calc_retry_delay(attempt, retry_status_code, retry_after)
                self._wait_before_retry(delay, cancel_checker)

        logger.error(
            build_log_message(
                "api_call_failed",
                request_id=request_id,
                model=self.model_name,
                max_retries=self.MAX_RETRIES,
                duration_ms=elapsed_ms(started_at),
                error=last_error
            ),
            exc_info=(type(last_error), last_error, getattr(last_error, "__traceback__", None))
        )
        raise last_error

    def _calc_retry_delay(self, attempt, status_code=None, retry_after=None):
        base = min(self.RETRY_DELAY * (2 ** attempt), self.RETRY_MAX_DELAY)
        jitter = random.uniform(0, base * 0.5)
        delay = base + jitter
        if status_code == 429 and retry_after:
            delay = max(delay, retry_after)
        elif status_code in (502, 503):
            delay = max(delay, self.RETRY_DELAY * (2 ** (attempt + 1)))
        return min(delay, self.RETRY_MAX_DELAY)

    def _wait_before_retry(self, delay_seconds, cancel_checker=None):
        import time

        deadline = time.time() + delay_seconds
        while time.time() < deadline:
            if cancel_checker and cancel_checker():
                raise CancelledError("research cancelled")
            time.sleep(min(0.1, max(0.0, deadline - time.time())))

    def _normal_chat(self, payload, cancel_checker=None):
        response = self._request(payload, stream=False, cancel_checker=cancel_checker)
        try:
            result = response.json()
            log_event(logging.DEBUG, "api_response_received", stream=False)
            return result["choices"][0]["message"]["content"]
        finally:
            response.close()

    def _stream_chat(self, payload, callback, cancel_checker=None):
        response = self._request(payload, stream=True, cancel_checker=cancel_checker)
        try:
            full_content = ""
            for chunk in response.iter_lines():
                if cancel_checker and cancel_checker():
                    raise CancelledError("research cancelled")
                if chunk:
                    chunk_str = chunk.decode('utf-8').strip()
                    if chunk_str.startswith('data: '):
                        chunk_data = chunk_str[6:]
                        if chunk_data == '[DONE]':
                            break
                        try:
                            chunk_json = json.loads(chunk_data)
                            if 'choices' in chunk_json:
                                delta = chunk_json['choices'][0].get('delta', {})
                                if 'content' in delta:
                                    content = delta['content']
                                    full_content += content
                                    if callback:
                                        callback(content)
                        except json.JSONDecodeError:
                            pass
            log_event(logging.DEBUG, "api_response_received", stream=True, output_chars=len(full_content))
            return full_content
        finally:
            response.close()


class QwenLLMAdapter(OpenAICompatibleLLMAdapter):
    """通义千问 DashScope Generation API 适配器。"""

    def _dashscope_generation_url(self):
        base = re.sub(r"/compatible-mode/v1/?$", "", self.base_url, flags=re.IGNORECASE)
        base = re.sub(r"/api/v1/services/aigc/text-generation/generation/?$", "", base, flags=re.IGNORECASE)
        return f"{base}/api/v1/services/aigc/text-generation/generation"

    def _dashscope_headers(self, stream=False):
        headers = self._request_headers()
        if stream:
            headers["X-DashScope-SSE"] = "enable"
        return headers

    def _build_dashscope_payload(self, prompt, stream, use_search=False, temperature=0.7, max_tokens=None):
        parameters = {
            "result_format": "message",
            "temperature": temperature,
            "max_tokens": max_tokens or DEFAULT_MAX_OUTPUT_TOKENS,
        }
        if stream:
            parameters["incremental_output"] = True
        if use_search:
            parameters["enable_search"] = True
            parameters["search_options"] = {
                "forced_search": True,
                "search_strategy": "max",
                "enable_source": True,
                "enable_citation": False,
                "top_k": SEARCH_SOURCE_COUNT,
                "count": SEARCH_SOURCE_COUNT,
            }
        return {
            "model": self.model_name,
            "input": {
                "messages": [
                    {
                        "role": "user",
                        "content": prompt
                    }
                ]
            },
            "parameters": parameters
        }

    def _build_chat_payload(self, prompt, stream, use_search=False, temperature=0.7, max_tokens=None):
        return self._build_dashscope_payload(prompt, stream, use_search, temperature, max_tokens)

    def _dashscope_request(self, payload, *, stream=False, cancel_checker=None):
        if cancel_checker and cancel_checker():
            raise CancelledError("调研已被取消")
        response = self.session.post(
            self._dashscope_generation_url(),
            headers=self._dashscope_headers(stream=stream),
            json=payload,
            stream=stream,
            timeout=self.REQUEST_TIMEOUT
        )
        response.raise_for_status()
        if cancel_checker and cancel_checker():
            response.close()
            raise CancelledError("调研已被取消")
        return response

    def _extract_dashscope_sources(self, data):
        output = data.get("output") if isinstance(data, dict) else {}
        if not isinstance(output, dict):
            return []
        search_info = output.get("search_info") if isinstance(output.get("search_info"), dict) else {}
        raw_results = (
            search_info.get("search_results")
            or search_info.get("search_result")
            or output.get("search_results")
            or output.get("search_result")
            or []
        )
        return normalize_search_sources(raw_results)

    def _extract_dashscope_content(self, data):
        output = data.get("output") if isinstance(data, dict) else {}
        if not isinstance(output, dict):
            return ""
        choices = output.get("choices")
        if isinstance(choices, list) and choices:
            message = choices[0].get("message") if isinstance(choices[0], dict) else {}
            content = message.get("content") if isinstance(message, dict) else ""
            if isinstance(content, list):
                return "".join(
                    part.get("text", "") if isinstance(part, dict) else str(part)
                    for part in content
                )
            return str(content or "")
        return str(output.get("text") or "")

    def _normal_chat_payload(self, payload, cancel_checker=None, source_callback=None):
        response = self._dashscope_request(payload, stream=False, cancel_checker=cancel_checker)
        try:
            result = response.json()
            sources = self._extract_dashscope_sources(result)
            if sources and source_callback:
                source_callback(sources)
            log_event(
                logging.DEBUG,
                "api_response_received",
                stream=False,
                source="dashscope_generation",
                count=len(sources)
            )
            return self._extract_dashscope_content(result)
        finally:
            response.close()

    def _stream_chat_payload(self, payload, callback, cancel_checker=None, source_callback=None):
        response = self._dashscope_request(payload, stream=True, cancel_checker=cancel_checker)
        try:
            full_content = ""
            sources_sent = False
            for chunk in response.iter_lines():
                if cancel_checker and cancel_checker():
                    raise CancelledError("research cancelled")
                if not chunk:
                    continue
                chunk_str = chunk.decode('utf-8').strip()
                if chunk_str.startswith('data:'):
                    chunk_data = chunk_str[5:].strip()
                elif chunk_str.startswith('{'):
                    chunk_data = chunk_str
                else:
                    continue
                if chunk_data == '[DONE]':
                    break
                try:
                    chunk_json = json.loads(chunk_data)
                except json.JSONDecodeError:
                    continue

                if not sources_sent:
                    sources = self._extract_dashscope_sources(chunk_json)
                    if sources and source_callback:
                        source_callback(sources)
                        sources_sent = True

                content = self._extract_dashscope_content(chunk_json)
                if content:
                    full_content += content
                    if callback:
                        callback(content)

            log_event(
                logging.DEBUG,
                "api_response_received",
                stream=True,
                source="dashscope_generation",
                output_chars=len(full_content)
            )
            return full_content
        finally:
            response.close()


class GLMLLMAdapter(OpenAICompatibleLLMAdapter):
    """智谱 GLM / BigModel OpenAI 兼容适配器。"""

    def _build_payload(self, prompt, stream, use_search=False, temperature=0.7, max_tokens=None):
        payload = super()._build_payload(prompt, stream, use_search=False, temperature=temperature, max_tokens=max_tokens)
        if use_search:
            payload["tools"] = [{
                "type": "web_search",
                "web_search": {
                    "enable": True,
                    "search_engine": "search_pro",
                    "search_result": True,
                    "count": SEARCH_SOURCE_COUNT,
                    "search_recency_filter": "noLimit",
                    "content_size": "high"
                }
            }]
            payload["tool_choice"] = "auto"
        return payload


DeepSeekClient = OpenAICompatibleLLMAdapter  # 兼容旧代码中的类名引用


def is_qwen_config(model_name, base_url):
    model_lower = (model_name or "").lower()
    base_url_lower = (base_url or "").lower()
    return (
        "qwen" in model_lower
        or "通义" in (model_name or "")
        or "dashscope.aliyuncs.com" in base_url_lower
    )


def is_glm_config(model_name, base_url):
    model_lower = (model_name or "").lower()
    base_url_lower = (base_url or "").lower()
    return (
        "glm" in model_lower
        or "bigmodel.cn" in base_url_lower
        or "zhipu" in base_url_lower
        or "智谱" in (model_name or "")
    )


def max_output_tokens_for_request(model_name, base_url, output_format="markdown"):
    if output_format != "html":
        return DEFAULT_MAX_OUTPUT_TOKENS
    if is_glm_config(model_name, base_url):
        return GLM_HTML_MAX_OUTPUT_TOKENS
    if is_qwen_config(model_name, base_url):
        return QWEN_HTML_MAX_OUTPUT_TOKENS
    return GENERIC_HTML_MAX_OUTPUT_TOKENS


def create_llm_adapter(api_key, base_url, model_name):
    """根据模型配置创建大模型适配器。后续新增模型时优先扩展这里。"""
    if is_qwen_config(model_name, base_url):
        return QwenLLMAdapter(api_key, base_url, model_name)
    if is_glm_config(model_name, base_url):
        return GLMLLMAdapter(api_key, base_url, model_name)
    return OpenAICompatibleLLMAdapter(api_key, base_url, model_name)


class BaseSearchProvider:
    """搜索来源提供器基类，和大模型生成逻辑解耦。"""

    source_name = "search"
    status_message = "正在检索采购来源…"
    status_detail = "正在获取招投标与采购相关搜索结果"

    def can_search(self):
        return False

    def search(self, query, *, count=SEARCH_SOURCE_COUNT, cancel_checker=None, request_id=None):
        return []

    def close(self):
        pass


class NoopSearchProvider(BaseSearchProvider):
    """未启用独立结构化搜索时的空实现。"""

    source_name = "none"


class GLMSearchProvider(BaseSearchProvider):
    """复用智谱 GLM Web Search API 获取结构化来源。"""

    source_name = "glm_web_search"

    def __init__(self, llm_adapter):
        self.api_key = getattr(llm_adapter, "api_key", "")
        self.base_url = getattr(llm_adapter, "base_url", "").rstrip("/")
        self.model_name = getattr(llm_adapter, "model_name", "")
        self.session = requests.Session()
        self.session.headers.update({
            "Content-Type": "application/json",
            "User-Agent": "AI-Market-Research/5.0"
        })

    def can_search(self):
        return is_glm_config(self.model_name, self.base_url)

    def close(self):
        self.session.close()

    def _request_headers(self):
        return {
            "Authorization": f"Bearer {self.api_key}"
        }

    def _web_search_url(self):
        base = re.sub(r"/chat/completions/?$", "", self.base_url, flags=re.IGNORECASE)
        return f"{base}/web_search"

    def search(self, query, *, count=SEARCH_SOURCE_COUNT, cancel_checker=None, request_id=None):
        if not self.can_search():
            return []
        if cancel_checker and cancel_checker():
            raise CancelledError("调研已被取消")

        payload = {
            "search_query": clean_search_source_text(query, 160),
            "search_engine": "search_pro",
            "search_intent": False,
            "count": count,
            "search_recency_filter": "noLimit",
            "content_size": "high"
        }
        response = self.session.post(
            self._web_search_url(),
            headers=self._request_headers(),
            json=payload,
            timeout=OpenAICompatibleLLMAdapter.REQUEST_TIMEOUT
        )
        response.raise_for_status()
        try:
            if cancel_checker and cancel_checker():
                raise CancelledError("调研已被取消")
            data = response.json()
            data_body = data.get("data") if isinstance(data.get("data"), dict) else {}
            raw_results = (
                data.get("search_result")
                or data.get("search_results")
                or data.get("results")
                or data_body.get("search_result")
                or data_body.get("search_results")
                or data_body.get("results")
                or []
            )
            sources = normalize_search_sources(raw_results)
            log_event(
                logging.INFO,
                "api_response_received",
                request_id=request_id,
                stream=False,
                source=self.source_name,
                count=len(sources)
            )
            return sources
        finally:
            response.close()


class DuckDuckGoSearchProvider(BaseSearchProvider):
    """通用搜索来源提供器，给不支持结构化搜索的模型补充公开来源。"""

    source_name = "duckduckgo_html"
    search_url = "https://html.duckduckgo.com/html/"
    status_message = "正在通过通用搜索检索采购来源…"
    status_detail = "正在获取公开网页中的招投标与采购相关搜索结果"

    def __init__(self):
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                          "(KHTML, like Gecko) Chrome/124.0 Safari/537.36"
        })

    def can_search(self):
        return True

    def close(self):
        self.session.close()

    def _build_query(self, query):
        base = clean_search_source_text(query, 180)
        if not base:
            return PROCUREMENT_SEARCH_KEYWORDS
        return f"{base} {PROCUREMENT_SEARCH_KEYWORDS}"

    def _resolve_link(self, raw_link):
        link = html.unescape(str(raw_link or "")).strip()
        if link.startswith("//"):
            link = "https:" + link
        parsed = urlparse(link)
        if parsed.netloc.endswith("duckduckgo.com") and parsed.path.startswith("/l/"):
            uddg = parse_qs(parsed.query).get("uddg", [""])[0]
            if uddg:
                return unquote(uddg)
        return link

    def _strip_html(self, value):
        text = re.sub(r"<[^>]+>", " ", value or "")
        return clean_search_source_text(html.unescape(text))

    def _parse_results(self, html_text, count):
        anchors = re.findall(
            r'<a[^>]+class=["\'][^"\']*result__a[^"\']*["\'][^>]+href=["\']([^"\']+)["\'][^>]*>(.*?)</a>',
            html_text or "",
            flags=re.IGNORECASE | re.DOTALL
        )
        snippet_matches = re.findall(
            r'<(?:a|div)[^>]+class=["\'][^"\']*result__snippet[^"\']*["\'][^>]*>(.*?)</(?:a|div)>',
            html_text or "",
            flags=re.IGNORECASE | re.DOTALL
        )

        raw_results = []
        seen = set()
        for idx, (raw_link, raw_title) in enumerate(anchors):
            title = self._strip_html(raw_title)
            link = self._resolve_link(raw_link)
            content = self._strip_html(snippet_matches[idx]) if idx < len(snippet_matches) else ""
            dedupe_key = (title, link)
            if not title or dedupe_key in seen:
                continue
            seen.add(dedupe_key)
            raw_results.append({
                "title": title,
                "link": link,
                "content": content,
                "media": urlparse(link).netloc,
            })
            if len(raw_results) >= count * 2:
                break
        return normalize_search_sources(raw_results)[:count]

    def search(self, query, *, count=SEARCH_SOURCE_COUNT, cancel_checker=None, request_id=None):
        if cancel_checker and cancel_checker():
            raise CancelledError("调研已被取消")
        response = self.session.get(
            self.search_url,
            params={"q": self._build_query(query)},
            timeout=OpenAICompatibleLLMAdapter.REQUEST_TIMEOUT
        )
        response.raise_for_status()
        try:
            if cancel_checker and cancel_checker():
                raise CancelledError("调研已被取消")
            sources = self._parse_results(response.text, count)
            log_event(
                logging.INFO,
                "api_response_received",
                request_id=request_id,
                stream=False,
                source=self.source_name,
                count=len(sources)
            )
            return sources
        finally:
            response.close()


def create_search_provider(llm_adapter, *, use_search=True):
    """选择独立搜索来源提供器。通用 DuckDuckGo/SearXNG 可在这里接入。"""
    if not use_search:
        return NoopSearchProvider()
    model_name = getattr(llm_adapter, "model_name", "")
    base_url = getattr(llm_adapter, "base_url", "")
    if is_glm_config(model_name, base_url):
        return GLMSearchProvider(llm_adapter)
    return DuckDuckGoSearchProvider()


# =========================
# REPORT TEMPLATE MANAGER
# =========================

def _safe_template_file_stem(name):
    stem = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", str(name or "").strip(), flags=re.UNICODE)
    stem = stem.strip("._ ")
    return stem or "template"


def _markdown_escape_table_cell(text):
    cell = re.sub(r"\s+", " ", str(text or "").replace("\n", " / ")).strip()
    return cell.replace("|", "\\|") or "-"


def _docx_iter_blocks(document):
    for child in document.element.body.iterchildren():
        if child.tag.endswith("}p"):
            yield Paragraph(child, document)
        elif child.tag.endswith("}tbl"):
            yield Table(child, document)


def _docx_paragraph_to_markdown(text, first_text=False):
    text = str(text or "").strip()
    if not text:
        return ""
    if text.startswith("#"):
        return text
    if first_text:
        return f"# {text}"
    if re.match(r"^[一二三四五六七八九十]+、", text):
        return f"## {text}"
    if re.match(r"^（[一二三四五六七八九十]+）", text):
        return f"### {text}"
    if re.match(r"^\d+[、.．]", text):
        return f"#### {text}"
    return text


def read_docx_template_as_markdown(file_path):
    document = Document(file_path)
    parts = []
    first_text = True
    for block in _docx_iter_blocks(document):
        if isinstance(block, Paragraph):
            text = block.text.strip()
            if not text:
                continue
            parts.append(_docx_paragraph_to_markdown(text, first_text=first_text))
            first_text = False
        elif isinstance(block, Table):
            rows = []
            for row in block.rows:
                cells = [_markdown_escape_table_cell(cell.text) for cell in row.cells]
                if any(cell and cell != "-" for cell in cells):
                    rows.append(cells)
            if not rows:
                continue
            col_count = max(len(row) for row in rows)
            normalized = [row + ["-"] * (col_count - len(row)) for row in rows]
            header = normalized[0]
            separator = ["---"] * col_count
            body = normalized[1:]
            table_lines = [
                "| " + " | ".join(header) + " |",
                "| " + " | ".join(separator) + " |",
            ]
            table_lines.extend("| " + " | ".join(row) + " |" for row in body)
            parts.append("\n".join(table_lines))
            first_text = False
    return "\n\n".join(part for part in parts if part).strip()


def _extract_raw_table_vmerge(docx_path):
    """Read raw table merge metadata from document.xml before python-docx flattens it."""
    try:
        with zipfile.ZipFile(docx_path) as zf:
            xml_bytes = zf.read("word/document.xml")
        root = ET.fromstring(xml_bytes)
        ns = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
        tables = []
        for tbl in root.iter(f"{ns}tbl"):
            table_rows = []
            for tr in list(tbl):
                if tr.tag != f"{ns}tr":
                    continue
                row_cells = []
                for tc in list(tr):
                    if tc.tag != f"{ns}tc":
                        continue
                    tc_pr = tc.find(f"{ns}tcPr")
                    colspan = 1
                    v_merge = None
                    if tc_pr is not None:
                        grid_span = tc_pr.find(f"{ns}gridSpan")
                        if grid_span is not None:
                            try:
                                colspan = max(1, int(grid_span.get(f"{ns}val", "1")))
                            except ValueError:
                                colspan = 1
                        vm = tc_pr.find(f"{ns}vMerge")
                        if vm is not None:
                            vm_val = vm.get(f"{ns}val")
                            v_merge = "restart" if vm_val == "restart" else "continue"
                    row_cells.append({"colspan": colspan, "v_merge": v_merge})
                if row_cells:
                    table_rows.append(row_cells)
            if table_rows:
                tables.append(table_rows)
        return tables
    except Exception as e:
        logger.warning(f"读取模板表格合并信息失败: {e}")
        return []


def _docx_iter_blocks_with_format(document):
    parent_elm = document.element.body
    for child in parent_elm.iterchildren():
        if isinstance(child, CT_P):
            yield Paragraph(child, document)
        elif isinstance(child, CT_Tbl):
            yield Table(child, document)


def _run_has_page_break(run):
    try:
        return any(br.get(qn("w:type")) == "page" for br in run._element.iter(qn("w:br")))
    except Exception:
        return False


def _paragraph_has_page_break(paragraph):
    return any(_run_has_page_break(run) for run in paragraph.runs)


def _paragraph_has_page_break_before(paragraph):
    try:
        p_pr = paragraph._element.pPr
        return p_pr is not None and p_pr.find(qn("w:pageBreakBefore")) is not None
    except Exception:
        return False


def _page_break_html():
    return '<div class="page-break" style="page-break-before: always;"></div>'


def _paragraph_font_size_pt(paragraph):
    first_run = next((run for run in paragraph.runs if run.text.strip()), None)
    if first_run and first_run.font.size:
        return first_run.font.size.pt
    try:
        if paragraph.style and paragraph.style.font and paragraph.style.font.size:
            return paragraph.style.font.size.pt
    except Exception:
        pass
    return 12


def _get_paragraph_heading_level(paragraph):
    try:
        style_name = (paragraph.style.name or "").strip()
        for prefix in ("Heading ", "标题 "):
            if style_name.startswith(prefix):
                level = int(style_name.split(" ", 1)[1])
                return min(level, 6) if 1 <= level <= 9 else None
        p_pr = paragraph._element.find(qn("w:pPr"))
        if p_pr is not None:
            outline = p_pr.find(qn("w:outlineLvl"))
            if outline is not None:
                val = outline.get(qn("w:val"))
                if val is not None:
                    level = int(val) + 1
                    return min(level, 6) if 1 <= level <= 9 else None
    except Exception:
        pass
    return None


def _get_first_line_indent_chars(paragraph):
    try:
        p_pr = paragraph._element.find(qn("w:pPr"))
        if p_pr is not None:
            ind = p_pr.find(qn("w:ind"))
            if ind is not None:
                first_line_chars = ind.get(qn("w:firstLineChars"))
                if first_line_chars:
                    value = int(first_line_chars) / 100
                    return value if value > 0 else None
                first_line = ind.get(qn("w:firstLine"))
                if first_line:
                    value = (int(first_line) / 20) / _paragraph_font_size_pt(paragraph)
                    return value if value > 0 else None
        indent = paragraph.paragraph_format.first_line_indent
        if indent is None and paragraph.style is not None:
            indent = paragraph.style.paragraph_format.first_line_indent
        if indent is not None and indent.pt > 0:
            value = indent.pt / _paragraph_font_size_pt(paragraph)
            return value if value > 0 else None
    except Exception:
        pass
    return None


def _word_run_to_html(run):
    text = html.escape(run.text or "").replace("\n", "<br>")
    has_page_break = _run_has_page_break(run)
    if not text and not has_page_break:
        return ""

    style_parts = []
    if run.font.name:
        style_parts.append(f"font-family: {run.font.name}")
    if run.font.size:
        style_parts.append(f"font-size: {run.font.size.pt:g}pt")
    if run.font.color and run.font.color.rgb:
        style_parts.append(f"color: #{run.font.color.rgb}")
    if style_parts:
        text = f"<span style=\"{'; '.join(style_parts)}\">{text}</span>"
    if run.underline:
        text = f"<u>{text}</u>"
    if run.italic:
        text = f"<i>{text}</i>"
    if run.bold:
        text = f"<b>{text}</b>"
    if has_page_break:
        text += _page_break_html()
    return text


def _word_paragraph_to_html(paragraph):
    paragraph_has_break = _paragraph_has_page_break(paragraph)
    if not paragraph.text.strip() and not paragraph_has_break:
        return ""

    styles = []
    prefix_html = _page_break_html() if _paragraph_has_page_break_before(paragraph) else ""
    if paragraph.alignment == WD_ALIGN_PARAGRAPH.CENTER:
        styles.append("text-align: center")
    elif paragraph.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
        styles.append("text-align: right")
    elif paragraph.alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
        styles.append("text-align: justify")

    paragraph_format = paragraph.paragraph_format
    if paragraph_format.line_spacing:
        line_spacing = paragraph_format.line_spacing
        if isinstance(line_spacing, (int, float)):
            styles.append(f"line-height: {line_spacing:g}")
        elif hasattr(line_spacing, "pt"):
            styles.append(f"line-height: {line_spacing.pt:g}pt")
    if paragraph_format.space_before:
        styles.append(f"margin-top: {paragraph_format.space_before.pt:g}pt")
    if paragraph_format.space_after:
        styles.append(f"margin-bottom: {paragraph_format.space_after.pt:g}pt")

    first_line_indent = _get_first_line_indent_chars(paragraph)
    if first_line_indent:
        styles.append(f"text-indent: {first_line_indent:g}ch")

    first_run = next((run for run in paragraph.runs if run.text.strip()), None)
    if first_run:
        if first_run.font.name:
            styles.append(f"font-family: {first_run.font.name}")
        if first_run.font.size:
            styles.append(f"font-size: {first_run.font.size.pt:g}pt")

    inner_html = "".join(_word_run_to_html(run) for run in paragraph.runs if run.text or _run_has_page_break(run))
    if not inner_html:
        inner_html = html.escape(paragraph.text).replace("\n", "<br>")
    if not paragraph.text.strip() and paragraph_has_break:
        return prefix_html or _page_break_html()

    style_attr = f" style=\"{'; '.join(styles)}\"" if styles else ""
    heading_level = _get_paragraph_heading_level(paragraph)
    if heading_level:
        return f"{prefix_html}<h{heading_level}{style_attr}>{inner_html}</h{heading_level}>"
    return f"{prefix_html}<p{style_attr}>{inner_html}</p>"


def _word_table_to_html(table, raw_grid=None):
    num_rows = len(table.rows)
    if num_rows == 0:
        return ""

    row_data = []
    max_cols = 0
    for row_index, row in enumerate(table.rows):
        cells_info = []
        seen_tc_ids = set()
        raw_cells = raw_grid[row_index] if raw_grid and row_index < len(raw_grid) else None
        raw_index = 0
        for cell in row.cells:
            tc_id = id(cell._tc)
            if tc_id in seen_tc_ids:
                continue
            seen_tc_ids.add(tc_id)
            colspan = 1
            v_merge_val = None
            tc_pr = cell._tc.tcPr
            if raw_cells and raw_index < len(raw_cells):
                raw_cell = raw_cells[raw_index]
                colspan = raw_cell.get("colspan", 1)
                v_merge_val = raw_cell.get("v_merge")
            elif tc_pr is not None:
                grid_span = tc_pr.grid_span
                if grid_span is not None and grid_span > 1:
                    colspan = grid_span
                v_merge = tc_pr.vMerge
                if v_merge is not None:
                    v_merge_val = v_merge.val
            raw_index += 1
            cells_info.append({
                "cell": cell,
                "colspan": max(1, int(colspan or 1)),
                "v_merge": v_merge_val,
                "is_restart": v_merge_val == "restart",
            })
        row_data.append(cells_info)
        max_cols = max(max_cols, sum(item["colspan"] for item in cells_info))
    if max_cols == 0:
        return ""

    grid = [[None] * max_cols for _ in range(num_rows)]
    for row_index, cells_info in enumerate(row_data):
        col = 0
        for cell_info in cells_info:
            while col < max_cols and grid[row_index][col] is not None:
                col += 1
            if col >= max_cols:
                break
            if cell_info["v_merge"] is not None and not cell_info["is_restart"]:
                for prev_row in range(row_index - 1, -1, -1):
                    if grid[prev_row][col] is not None and grid[prev_row][col].get("is_restart"):
                        grid[prev_row][col]["rowspan"] += 1
                        break
                for cc in range(col, min(max_cols, col + cell_info["colspan"])):
                    grid[row_index][cc] = {"covered": True}
                col += cell_info["colspan"]
                continue
            cell_info["rowspan"] = 1
            for cc in range(col, min(max_cols, col + cell_info["colspan"])):
                grid[row_index][cc] = cell_info
            col += cell_info["colspan"]

    rows_html = []
    for row_index in range(num_rows):
        cells_html = []
        col = 0
        while col < max_cols:
            cell_info = grid[row_index][col]
            if cell_info is None:
                cells_html.append('<td style="border: 1px solid black; padding: 6px; vertical-align: top;"><p></p></td>')
                col += 1
                continue
            if cell_info.get("covered"):
                col += 1
                continue
            cell = cell_info["cell"]
            paragraphs_html = []
            for paragraph in cell.paragraphs:
                paragraph_html = _word_paragraph_to_html(paragraph)
                if paragraph_html:
                    paragraphs_html.append(paragraph_html)
            if not paragraphs_html:
                fallback = html.escape(cell.text.strip())
                paragraphs_html.append(f"<p>{fallback}</p>" if fallback else "<p></p>")
            attrs = 'style="border: 1px solid black; padding: 6px; vertical-align: top;"'
            colspan = cell_info["colspan"]
            rowspan = cell_info.get("rowspan", 1)
            if colspan > 1:
                attrs += f' colspan="{colspan}"'
            if rowspan > 1:
                attrs += f' rowspan="{rowspan}"'
            cells_html.append(f"<td {attrs}>{''.join(paragraphs_html)}</td>")
            col += colspan
        if cells_html:
            row_style = ""
            try:
                if table.rows[row_index].height:
                    row_style = f' style="height: {table.rows[row_index].height.pt:g}pt;"'
            except Exception:
                row_style = ""
            rows_html.append(f"<tr{row_style}>" + "".join(cells_html) + "</tr>")
    if not rows_html:
        return ""
    return (
        '<table width="100%" cellspacing="0" cellpadding="0" '
        'style="border-collapse: collapse; border-spacing: 0; width: 100%; font-size: 12pt;">'
        + "".join(rows_html)
        + "</table>"
    )


def read_docx_template_as_html(file_path):
    try:
        document = Document(file_path)
        raw_table_grids = _extract_raw_table_vmerge(file_path)
        html_parts = [
            "<html><head><meta charset=\"utf-8\"><style>",
            "body { font-family: SimSun, serif; line-height: 1.5; }",
            "p { margin: 10px 0; }",
            "b { font-weight: bold; } i { font-style: italic; } u { text-decoration: underline; }",
            "table { border-collapse: collapse; width: 100%; margin: 12px 0; }",
            "td, th { border: 1px solid black; padding: 6px; vertical-align: top; }",
            ".page-break { page-break-before: always; }",
            "</style></head><body>",
        ]
        table_index = 0
        for block in _docx_iter_blocks_with_format(document):
            if isinstance(block, Paragraph):
                paragraph_html = _word_paragraph_to_html(block)
                if paragraph_html:
                    html_parts.append(paragraph_html)
            elif isinstance(block, Table):
                raw_grid = raw_table_grids[table_index] if table_index < len(raw_table_grids) else None
                table_index += 1
                table_html = _word_table_to_html(block, raw_grid=raw_grid)
                if table_html:
                    html_parts.append(table_html)
        html_parts.append("</body></html>")
        return "".join(html_parts)
    except Exception as e:
        logger.warning(f"读取Word模板HTML格式失败: {e}")
        return None


def strip_html_code_fence(content):
    text = str(content or "").strip()
    full_match = re.fullmatch(r"```(?:html?|xhtml|markdown|md)?\s*(.*?)\s*```", text, flags=re.IGNORECASE | re.DOTALL)
    if full_match:
        return full_match.group(1).strip()
    text = re.sub(r"^\s*```(?:html?|xhtml|markdown|md)?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"\s*```\s*$", "", text)
    return re.sub(r"```(?:html?|xhtml)\s*(.*?)\s*```", r"\1", text, flags=re.IGNORECASE | re.DOTALL).strip()


def is_probably_html_content(content):
    text = strip_html_code_fence(content)
    return bool(re.search(r"</?(html|body|div|p|h[1-6]|table|tr|td|span|section|center)\b", text, flags=re.IGNORECASE))


def wrap_html_document(body_html):
    text = strip_html_code_fence(body_html)
    if re.search(r"<html\b", text, flags=re.IGNORECASE):
        return text
    return (
        '<html><head><meta charset="utf-8"></head><body>'
        + text
        + "</body></html>"
    )


def markdown_to_template_html(md_text, template_html=""):
    body_html = render_markdown(md_text or "")
    if template_html and re.search(r"<body\b", template_html, flags=re.IGNORECASE):
        style_match = re.search(r"<head[^>]*>(.*?)</head>", template_html, flags=re.IGNORECASE | re.DOTALL)
        head_html = style_match.group(1) if style_match else '<meta charset="utf-8">'
        return f"<html><head>{head_html}</head><body>{body_html}</body></html>"
    return wrap_html_document(body_html)


def extract_html_tables(html_content):
    return re.findall(r"<table\b[^>]*>.*?</table>", str(html_content or ""), flags=re.IGNORECASE | re.DOTALL)


def ensure_template_tables_in_html(html_content, template_html=""):
    """If a user-template result dropped all tables, append template table skeletons."""
    html_content = wrap_html_document(html_content)
    template_tables = extract_html_tables(template_html)
    if not template_tables or extract_html_tables(html_content):
        return html_content

    tables_block = (
        '<div class="template-table-fallback">'
        '<p style="font-weight: bold;">模板表格</p>'
        + "".join(template_tables)
        + "</div>"
    )
    if re.search(r"</body>", html_content, flags=re.IGNORECASE):
        return re.sub(r"</body>", tables_block + "</body>", html_content, count=1, flags=re.IGNORECASE)
    return html_content + tables_block


def normalize_template_html_content(content, template_html="", *, ensure_tables=True):
    text = strip_html_code_fence(content)
    if is_probably_html_content(text):
        html_doc = wrap_html_document(text)
    else:
        html_doc = markdown_to_template_html(text, template_html)
    if ensure_tables:
        return ensure_template_tables_in_html(html_doc, template_html)
    return html_doc


def html_output_looks_incomplete(content):
    """Heuristic check for model output that likely stopped before closing HTML."""
    text = strip_html_code_fence(content)
    if not text:
        return False
    if re.search(r"<[^>\n]*$", text):
        return True
    for tag in ("table", "thead", "tbody", "tr", "td", "th", "ul", "ol", "li"):
        open_count = len(re.findall(rf"<{tag}\b", text, flags=re.IGNORECASE))
        close_count = len(re.findall(rf"</{tag}>", text, flags=re.IGNORECASE))
        if open_count > close_count:
            return True
    return False


def build_template_prompt_content(template_markdown, template_html=""):
    """Build a compact template description for the model; keep full HTML local."""
    content = str(template_markdown or "").strip()
    notes = []
    if re.search(r"\b(?:rowspan|colspan)\s*=", str(template_html or ""), flags=re.IGNORECASE):
        notes.append("模板包含合并单元格；生成 HTML 表格时如对应表格需要合并结构，可使用 colspan/rowspan 表达。")
    notes.append("模板仅用于确定章节顺序、标题层级、表格列项和签名栏；字体、缩进、边框等样式由本地模板渲染与导出层处理。")
    return content + "\n\n## 模板格式提示\n" + "\n".join(f"- {note}" for note in notes)


class TemplateManager:
    """管理内置结构模板与用户上传的 docx 模板。"""

    INDEX_FILE_NAME = "index.json"
    UNRELATED_KEYWORDS = ("简历", "劳动合同", "租赁合同", "发票", "会议纪要", "论文", "病历")
    REQUIRED_TOPIC_KEYWORDS = ("调研", "采购", "供应商", "服务商", "市场", "报价", "实地")

    def __init__(self, config_dir):
        self.config_dir = config_dir
        self.templates_dir = os.path.join(config_dir, "templates")
        self.index_file = os.path.join(self.templates_dir, self.INDEX_FILE_NAME)
        self.ensure_storage()

    def ensure_storage(self):
        os.makedirs(self.templates_dir, exist_ok=True)
        if not os.path.exists(self.index_file):
            self._write_user_index([])

    def builtin_templates(self):
        return [
            {
                "id": BUILTIN_MATERIAL_TEMPLATE_ID,
                "name": "内置默认模板（物资类）",
                "source": "builtin",
                "type": "物资类采购",
                "file_path": "",
                "created_at": "",
            },
            {
                "id": BUILTIN_SERVICE_TEMPLATE_ID,
                "name": "内置默认模板（服务类）",
                "source": "builtin",
                "type": "服务类采购",
                "file_path": "",
                "created_at": "",
            },
        ]

    def default_template_id(self, procurement_type):
        if procurement_type == "服务类采购":
            return BUILTIN_SERVICE_TEMPLATE_ID
        return BUILTIN_MATERIAL_TEMPLATE_ID

    def _read_user_index(self):
        self.ensure_storage()
        try:
            with open(self.index_file, "r", encoding="utf-8") as f:
                data = json.load(f)
        except Exception as e:
            logger.warning(f"读取模板索引失败，已使用空索引: {e}")
            return []
        if not isinstance(data, list):
            return []
        templates = []
        for item in data:
            if not isinstance(item, dict):
                continue
            template_id = str(item.get("id") or "").strip()
            name = str(item.get("name") or "").strip()
            file_path = str(item.get("file_path") or "").strip()
            procurement_type = str(item.get("type") or "物资类采购").strip()
            if not template_id or not name or not file_path:
                continue
            if not os.path.isabs(file_path):
                file_path = os.path.join(self.templates_dir, file_path)
            templates.append({
                "id": template_id,
                "name": name,
                "source": "user",
                "type": procurement_type if procurement_type in {"物资类采购", "服务类采购"} else "物资类采购",
                "file_path": file_path,
                "created_at": str(item.get("created_at") or ""),
            })
        return templates

    def _write_user_index(self, templates):
        os.makedirs(self.templates_dir, exist_ok=True)
        with open(self.index_file, "w", encoding="utf-8") as f:
            json.dump(templates, f, ensure_ascii=False, indent=2)

    def list_templates(self, procurement_type=None):
        templates = self.builtin_templates() + self._read_user_index()
        if procurement_type:
            templates = [
                item for item in templates
                if item.get("type") == procurement_type or item.get("source") == "builtin" and item.get("type") == procurement_type
            ]
        return templates

    def get_template(self, template_id, procurement_type="物资类采购"):
        template_id = str(template_id or "").strip()
        for item in self.list_templates():
            if item.get("id") == template_id:
                if item.get("source") == "user" and not os.path.exists(item.get("file_path") or ""):
                    break
                return item
        default_id = self.default_template_id(procurement_type)
        for item in self.builtin_templates():
            if item.get("id") == default_id:
                return item
        return self.builtin_templates()[0]

    def validate_template_content(self, content):
        text = str(content or "").strip()
        if len(text) < 100:
            raise ValueError("模板内容过短，建议至少包含标题、章节和表格")
        if not re.search(r"^#\s+", text, flags=re.MULTILINE):
            raise ValueError("模板缺少一级标题")
        if len(re.findall(r"^##\s+", text, flags=re.MULTILINE)) < 2:
            raise ValueError("模板至少应包含两个一级章节")
        if not any(keyword in text for keyword in self.REQUIRED_TOPIC_KEYWORDS):
            raise ValueError("模板内容不像采购/市场调研模板，请检查文件是否选错")
        if any(keyword in text for keyword in self.UNRELATED_KEYWORDS):
            raise ValueError("模板可能与采购市场调研无关，请选择调研报告模板")
        return True

    def read_template_content(self, template):
        if not template or template.get("source") == "builtin":
            return None
        file_path = template.get("file_path") or ""
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"模板文件不存在: {file_path}")
        content = read_docx_template_as_markdown(file_path)
        self.validate_template_content(content)
        return content

    def read_template_payload(self, template):
        template = template or {}
        if template.get("source") != "user":
            return {
                "content_format": "markdown",
                "render_pipeline": "default_markdown",
                "template_markdown": None,
                "template_html": "",
                "prompt_template_content": None,
                "template_path": "",
            }

        file_path = template.get("file_path") or ""
        if not os.path.exists(file_path):
            raise FileNotFoundError(f"模板文件不存在: {file_path}")

        template_markdown = read_docx_template_as_markdown(file_path)
        self.validate_template_content(template_markdown)
        template_html = read_docx_template_as_html(file_path)
        if not template_html:
            template_html = markdown_to_template_html(template_markdown)
        return {
            "content_format": "html",
            "render_pipeline": "template_html",
            "template_markdown": template_markdown,
            "template_html": template_html,
            "prompt_template_content": build_template_prompt_content(template_markdown, template_html),
            "template_path": file_path,
        }

    def template_snapshot(self, template, content=None):
        if template and template.get("source") == "user":
            return content or self.read_template_content(template)
        template = template or {}
        return (
            f"内置结构模板：{template.get('name') or '内置默认模板'}\n"
            f"适用采购类型：{template.get('type') or '物资类采购'}\n"
            "模板内容由当前版本 PromptBuilder 内置生成。"
        )

    def import_docx(self, source_path, procurement_type):
        source_path = os.path.abspath(source_path)
        if not source_path.lower().endswith(".docx"):
            raise ValueError("第一阶段仅支持上传 .docx 模板文件")
        content = read_docx_template_as_markdown(source_path)
        self.validate_template_content(content)

        name = os.path.splitext(os.path.basename(source_path))[0].strip() or "用户模板"
        normalized_name = name.casefold()
        normalized_type = procurement_type if procurement_type in {"物资类采购", "服务类采购"} else "物资类采购"
        for item in self._read_user_index():
            if (
                str(item.get("type") or "物资类采购") == normalized_type
                and str(item.get("name") or "").strip().casefold() == normalized_name
            ):
                raise ValueError(f"已存在同名模板「{name}」，请先重命名文件或删除旧模板")
        timestamp = datetime.datetime.now().strftime("%Y%m%d%H%M%S")
        template_id = f"user_{timestamp}_{random.randint(1000, 9999)}"
        file_name = f"{template_id}_{_safe_template_file_stem(name)}.docx"
        dest_path = os.path.join(self.templates_dir, file_name)
        if os.path.abspath(source_path) != os.path.abspath(dest_path):
            shutil.copy2(source_path, dest_path)

        metadata = {
            "id": template_id,
            "name": name,
            "source": "user",
            "type": normalized_type,
            "file_path": dest_path,
            "created_at": datetime.datetime.now().isoformat(),
        }
        templates = self._read_user_index()
        templates.append(metadata)
        self._write_user_index(templates)
        return metadata, content

    def rename_template(self, template_id, new_name):
        template_id = str(template_id or "").strip()
        new_name = str(new_name or "").strip()
        if not template_id:
            raise ValueError("未选择模板")
        if not new_name:
            raise ValueError("模板名称不能为空")
        templates = self._read_user_index()
        target_type = None
        for item in templates:
            if item.get("id") == template_id:
                target_type = str(item.get("type") or "物资类采购")
                break
        if target_type:
            normalized_name = new_name.casefold()
            for item in templates:
                if (
                    item.get("id") != template_id
                    and str(item.get("type") or "物资类采购") == target_type
                    and str(item.get("name") or "").strip().casefold() == normalized_name
                ):
                    raise ValueError(f"已存在同名模板「{new_name}」，请使用其他名称")
        for item in templates:
            if item.get("id") == template_id:
                item["name"] = new_name
                self._write_user_index(templates)
                return item
        raise ValueError("内置模板不能重命名，或未找到该用户模板")

    def delete_template(self, template_id):
        template_id = str(template_id or "").strip()
        if not template_id:
            raise ValueError("未选择模板")
        templates = self._read_user_index()
        kept = []
        removed = None
        for item in templates:
            if item.get("id") == template_id:
                removed = item
            else:
                kept.append(item)
        if not removed:
            raise ValueError("内置模板不能删除，或未找到该用户模板")
        file_path = str(removed.get("file_path") or "")
        if file_path and not os.path.isabs(file_path):
            file_path = os.path.join(self.templates_dir, file_path)
        if file_path and os.path.exists(file_path):
            os.remove(file_path)
        self._write_user_index(kept)
        return removed


# =========================
# PROMPT BUILDER
# =========================

class PromptBuilder:

    @staticmethod
    def build(
        target,
        spec_model,
        custom,
        template="标准",
        word_count="3000-5000",
        supplier_count=3,
        procurement_type="物资类采购",
        template_content=None,
        template_name=None,
        output_format="markdown"
    ):
        # 根据模板调整报告深度说明
        if template == "简短":
            depth_note = (
                "生成**精简版**采购市场调研报告：重点完成第一章至第四章，"
                "第五章仅对前3家重点供应商做简要深度调研（每家300字以内），"
                "第六章给出核心结论即可，全文简明扼要。"
            )
        elif template == "详细":
            depth_note = (
                "生成**详细版**采购市场调研报告：所有章节均需完整、内容详实、数据丰富；"
                "第五章对每家重点供应商单独成节详细分析（每家不少于500字）；"
                "第六章提供详尽的采购决策建议、风险矩阵及后续行动清单。"
            )
        else:  # 标准 / 用户自定义字数
            depth_note = (
                "生成**标准版**采购市场调研报告：结构完整、内容均衡，"
                "兼顾数据完整性与可读性，各章节重点突出。"
            )

        if template_content:
            return PromptBuilder._build_custom_template_prompt(
                target,
                spec_model,
                custom,
                depth_note,
                word_count,
                supplier_count,
                procurement_type,
                template_content,
                template_name,
                output_format=output_format
            )

        if procurement_type == "服务类采购":
            return PromptBuilder._build_service(target, spec_model, custom, depth_note, word_count, supplier_count)

        if template != "详细":
            return PromptBuilder._build_material_standard(target, spec_model, custom, word_count, supplier_count)

        # ── 按 supplier_count 动态生成模板行/章节，确保模板行数与指令数量严格一致 ──
        _ORD = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']
        _r3 = (
            "| 1 | [供应商名称] | [省市] | [金额] | [经营范围摘要] | [资质名称] | [电话/邮箱] | [初步沟通反馈] |\n"
            + "\n".join(f"| {i} | [供应商名称] | - | - | - | - | - | - |"
                        for i in range(2, supplier_count + 1))
        )
        _r4 = (
            "| 1 | [供应商1] | [型号] | [核心参数] | [金额] | [金额] | 是/否 | [周期] | [X年] | [X小时] | [技术优劣势] |\n"
            + "\n".join(f"| {i} | [供应商{i}] | - | - | - | - | - | - | - | - | - |"
                        for i in range(2, supplier_count + 1))
        )
        def _sec(n):
            ch = _ORD[n - 1] if n <= len(_ORD) else str(n)
            if n == 1:
                return (
                    f"### （{ch}）[供应商1全称]\n\n"
                    "#### 1. 企业综合实力\n"
                    "- **实缴资本**：[金额]万元\n- **职工规模**：[人数]人\n"
                    "- **核心团队**：[说明核心管理/技术团队背景]\n"
                    "- **行业资质**：[列明与本次采购相关的资质证书名称及编号]\n"
                    "- **荣誉/认证**：[如ISO体系认证、高新技术企业认定等]\n"
                    "- **信用状况**：[说明是否存在违法违规记录、法院失信记录等]\n\n"
                    "#### 2. 同类项目业绩\n\n"
                    "| 序号 | 项目名称 | 采购方 | 成交金额（万元） | 成交时间 | 项目地域 | 标的/服务核心内容 | 验收结果 |\n"
                    "|------|---------|-------|--------------|---------|---------|----------------|----------|\n"
                    "| 1 | [项目名称] | [单位名称] | [金额] | [年月] | [省市] | [内容摘要] | [已验收/进行中] |\n"
                    "| 2 | - | - | - | - | - | - | - |\n"
                    "| 3 | - | - | - | - | - | - | - |\n\n"
                    "#### 3. 标的技术/服务能力验证\n"
                    "- **技术匹配度**：[说明供应商提供的标的是否满足项目核心技术/服务要求]\n"
                    "- **定制化能力**：[是否可提供定制调整方案]\n"
                    "- **研发/生产支撑**：[研发团队规模、生产场地/服务场地、配套设备情况]\n"
                    "- **应急保障机制**：[异常情况应对预案]\n\n"
                    "#### 4. 售后与质保细则\n"
                    "- **质保期**：[X年]\n- **质保范围**：[说明覆盖范围及除外责任]\n"
                    "- **免费维修/更换条件**：[具体条件]\n"
                    "- **售后响应时效**：[如7×24小时/工作日，X小时内响应]\n"
                    "- **现场服务到达时效**：[X小时内到达]\n"
                    "- **质保期满后收费标准**：[说明或填\"-\"]\n"
                    "- **技术培训/操作指导**：[是否提供，内容及课时]\n\n"
                    "#### 5. 报价构成与议价空间\n"
                    "- **报价构成明细**：\n"
                    "  - 标的本体费用：[金额]元\n  - 运输/安装/调试费：[金额]元（含/不含）\n"
                    "  - 税费（增值税等）：[税率及金额]\n  - 其他费用：[说明]\n"
                    "- **初步议价空间**：[约X%，或具体可优惠金额]\n"
                    "- **议价条件**：[如批量采购、签订长期协议、预付款比例等]\n"
                )
            return (
                f"### （{ch}）[供应商{n}全称]\n\n"
                "#### 1. 企业综合实力\n[参照供应商1格式填写]\n\n"
                "#### 2. 同类项目业绩\n\n"
                "| 序号 | 项目名称 | 采购方 | 成交金额（万元） | 成交时间 | 项目地域 | 标的/服务核心内容 | 验收结果 |\n"
                "|------|---------|-------|--------------|---------|---------|----------------|----------|\n"
                "| 1 | - | - | - | - | - | - | - |\n"
                "| 2 | - | - | - | - | - | - | - |\n\n"
                "#### 3. 标的技术/服务能力验证\n[参照供应商1格式填写]\n\n"
                "#### 4. 售后与质保细则\n[参照供应商1格式填写]\n\n"
                "#### 5. 报价构成与议价空间\n[参照供应商1格式填写]\n"
            )
        _deep = "\n\n".join(_sec(n) for n in range(1, supplier_count + 1))

        return f"""
## 角色定位
你是一名拥有10年经验的政府/企业采购专业顾问，精通采购法规、供应商管理和市场价格分析。
你需要为「{target}」采购项目生成一份专业、规范、可直接用于采购决策的市场调研报告。

## 输出格式要求
1. 最终输出必须是严格规范的 Markdown 正文，不要输出解释、提示语、前言、后记、致谢或任何与报告无关的说明。
2. 报告标题必须单独占一行，并使用一级标题：
   # {target}采购项目市场调研报告
3. 一级章节必须使用二级标题（`##`），二级章节必须使用三级标题（`###`），更细项使用四级标题（`####`），不得跳级。
4. 所有表格必须使用标准 Markdown 表格格式，列名明确，列数一致，不得出现空白单元格；客观不适用处填写"-"，真实信息未公开或未核验到时填写"未检索到公开信息"。
5. 正文必须使用完整段落书写；除模板中明确要求的列表、表格外，不要随意增加零散短句、装饰符号或额外分隔线。
6. 报告内容禁止出现“报告编号”“报告日期”“生成时间”等字样。
7. 所有标题、正文、表格、列表必须排版正式、层级清楚，整体效果需适合直接导出为 Word 文档。

## 信息真实性与检索要求
1. 严格禁止编造供应商、服务商、报价、资质、联系方式、项目业绩、成交记录或任何无法核验的信息。
2. 供应商必须是真实存在且可通过公开渠道核验的企业或机构；优先选取在官方采购网站、招标投标网站、公共资源交易平台或供应商官网中出现过的主体。
3. 优先检索渠道包括：中国政府采购网、中国招标投标公共服务平台、全国公共资源交易平台、各省市政府采购网、各省市公共资源交易中心、国央企电子招采平台、行业主管部门招标公告平台、国家企业信用信息公示系统、供应商官方网站。
4. 每个供应商/服务商的关键事实必须尽量注明来源类型，例如"来源：中国政府采购网成交公告""来源：全国公共资源交易平台招标公告""来源：供应商官网""来源：国家企业信用信息公示系统"。
5. 如无法从公开渠道核验某项信息，不得自行估算或补全，应在对应单元格或段落中明确写"未检索到公开信息"。
6. 不得设置"采购公告+工商系统+官网"同时满足的三重核验门槛；大型厂商、品牌商、生产厂家可优先作为候选主体列入，缺失的报价、联系方式、具体型号字段标注"未检索到公开信息"。
7. 如无法核验到足够数量的真实供应商，不得为凑足数量而虚构主体；应仅列出已核验的真实供应商，并在报告中说明"公开渠道未检索到足够数量的可核验供应商"。
8. 最终报告不得保留"[供应商名称]""[金额]""[项目名称]"等模板占位符；对于未核验到的信息，统一改写为"未检索到公开信息"。

## 调研任务说明
- **采购标的**：{target}
- **规格型号**：{spec_model if spec_model else "未填写；需根据采购标的公开信息调研主流规格型号，不得编造用户指定型号"}
- **额外要求**：{custom if custom else "无"}
- **报告深度**：{depth_note}
- **调研厂家数量**：优先调研不少于 {supplier_count} 家真实可核验供应商；如公开渠道无法核验足够数量，不得编造补齐，应仅列出已核验供应商并说明不足原因。
- **总字数要求**：{word_count}字

## 规格型号强关联要求
1. 若用户填写了规格型号，必须将该规格型号作为本次调研的核心约束，围绕该规格型号检索供应商、报价、技术参数、替代型号和交付能力。
2. 报告中涉及“标的型号/规格”“核心技术参数”“报价对比”“推荐供应商”等内容时，必须明确回应用户填写的规格型号，不得转写为无关型号。
3. 如公开渠道无法核验该规格型号的供应、报价或参数，应明确写“未检索到公开信息”，并说明可核验的相近规格或替代型号。

## 报告结构（严格按照以下章节顺序和标题层级撰写）

# {target}采购项目市场调研报告

## 一、调研背景与目的

### （一）项目概述
说明本次调研对应的项目基本情况：
- **采购标的**：{target}
- **规格型号**：{spec_model if spec_model else "[未提供，需结合公开资料和采购需求梳理主流规格型号]"}
- **采购数量/规模**：[根据实际需求填写，如无具体信息填写"待采购方确认"]
- **采购用途**：[说明该采购标的的具体用途及对项目整体推进的核心价值]
- **预计采购时间**：[说明预计采购时间节点]

### （二）调研目的
本次市场调研的核心目的包括：
1. 筛选符合需求的潜在供应商，建立合格供应商候选库；
2. 收集市场真实报价，评估合理价格区间，为采购预算编制提供依据；
3. 验证采购标的技术可行性，确认市场供应能力；
4. 为采购方案（招标文件/询价方案）编制提供参考依据。

### （三）调研范围
- **地域范围**：[说明调研地域，如全国范围/特定省市]
- **供应商类型范围**：[如生产厂家、授权代理商、综合服务商等]
- **价格调研范围**：含税价、不含税价、是否含运输/安装/调试
- **服务调研范围**：交付周期、质保承诺、售后响应时效

## 二、调研方法与范围界定

### （一）调研方法
本次调研采用以下方法：
1. **官方采购与招投标平台检索**：优先检索中国政府采购网、中国招标投标公共服务平台、全国公共资源交易平台、各省市政府采购网、各省市公共资源交易中心、国央企电子招采平台等公开公告、成交结果和中标记录；
2. **企业真实性核验**：通过国家企业信用信息公示系统、供应商官网、企查查/天眼查等渠道核验企业名称、注册地址、经营范围、资质和联系方式；
3. **供应商询价**：仅在可核验供应商基础上，通过电话/线上问询方式收集报价及技术参数；无法核验的信息不得编造；
4. **公开招采数据溯源**：对历史成交价格、同类项目业绩和采购方信息进行来源说明；
5. **同行咨询**：参考行业专家或同类项目采购经验（如有），但不得替代真实供应商和公开来源核验。

### （二）供应商入围条件
| 条件类型 | 具体要求 |
|---------|---------|
| 注册资本 | [填写要求，如不低于XXX万元] |
| 成立年限 | [填写要求，如3年以上] |
| 行业资质 | [填写与采购标的相关的核心资质] |
| 同类业绩 | [填写要求，如近3年内有同类项目成功交付案例] |
| 信用状况 | 无重大违法违规记录，信用良好 |

### （三）采购标的筛选标准
- **技术参数/规格**：[必须优先围绕“{spec_model if spec_model else target}”填写核心技术指标；如用户未填写规格型号，则基于公开资料梳理主流规格]
- **服务配套要求**：[填写安装、调试、培训等配套要求]
- **交付标准**：[填写验收标准]

## 三、潜在供应商基础信息调研

### （一）供应商信息汇总表

| 序号 | 供应商名称 | 注册地址 | 注册资本（万元） | 核心经营范围 | 核心资质证书 | 联系方式 | 备注 |
|------|-----------|----------|----------------|------------|------------|---------|------|
{_r3}

*注：以上信息应优先来源于官方采购网站、招标投标网站、公共资源交易平台、国家企业信用信息公示系统、供应商官网及电话问询；信息截至本次调研资料收集完成时，后续如供应商信息变动，应以最新核验结果为准。无法公开核验的信息不得补造，应标注"未检索到公开信息"。*

### （二）信息获取渠道说明
说明各供应商信息的具体获取渠道及核实方式。

## 四、采购标的核心信息调研

### （一）报价及参数综合对比表

| 序号 | 供应商名称 | 标的型号/规格 | 核心技术参数/服务内容 | 含税报价（元） | 不含税报价（元） | 是否含运输/安装 | 交付周期 | 质保期限 | 售后响应时效 | 备注 |
|------|-----------|-------------|-------------------|------------|--------------|---------------|---------|---------|------------|------|
{_r4}

### （二）市场价格区间分析
- **最低报价**：[金额]元
- **最高报价**：[金额]元
- **中位报价**：[金额]元（**建议以此作为采购预算参考基准**）
- **价格差异原因**：[分析主要原因，如品牌溢价、技术差异、服务配套不同等]

## 五、重点供应商深度调研

*对筛选出的重点供应商逐一开展深度调研；如公开渠道可核验供应商少于 {supplier_count} 家，应仅分析已核验的真实供应商，并说明未达到数量要求的原因：*

{_deep}

## 六、调研结果分析与结论

### （一）市场整体情况分析

#### 1. 供应商维度
- **市场供应商数量及类型**：[分析符合条件的供应商数量、类型构成（生产厂家/代理商比例、大型/中小企业比例、本地/外地分布）]
- **市场竞争格局**：[分析头部供应商占比、市场集中度，是否存在垄断或充分竞争]
- **供应能力评估**：[分析市场整体供应能力能否满足本次采购需求]

#### 2. 采购标的维度
- **技术路线/服务模式多样性**：[分析市场主流技术路线或服务模式]
- **价格区间分布**：最低报价[X]元 / 最高报价[X]元 / 中位报价[X]元
- **核心差异点**：[分析各供应商在技术参数、服务配套、交付周期、质保条款等方面的主要差异]

### （二）采购决策建议

#### 1. 推荐供应商

| 推荐排序 | 供应商名称 | 推荐理由（核心优势） | 建议报价（元） |
|---------|-----------|------------------|-------------|
| **第一推荐** | [名称] | [价格/技术/业绩/服务等优势说明] | [金额] |
| **第二推荐** | [名称] | [优势说明] | [金额] |
| **第三推荐** | [名称] | [优势说明] | [金额] |

#### 2. 采购预算建议
- **建议预算金额**：不超过[X]元（含税）
- **预算依据**：参考市场中位报价[X]元，结合议价空间约[X]%，综合考量运输/安装/后续运维成本，建议采购控制价不超过[X]元

#### 3. 风险提示与应对建议

| 序号 | 风险类型 | 风险描述 | 发生可能性 | 应对建议 |
|------|---------|---------|----------|---------|
| 1 | 供货/交付延迟风险 | [具体描述] | 中/高/低 | [应对措施] |
| 2 | 技术参数不达标风险 | [具体描述] | 中/高/低 | [应对措施] |
| 3 | 售后无保障风险 | [具体描述] | 中/高/低 | [应对措施] |
| 4 | 价格虚高/围标风险 | [具体描述] | 中/高/低 | [应对措施] |
| 5 | 供应商资质造假风险 | [具体描述] | 中/高/低 | [应对措施] |

#### 4. 后续工作建议
1. 组织供应商现场演示/样品实物验证（适用于设备类采购）；
2. 对重点推荐供应商的同类项目业绩进行抽样核实；
3. 开展商务谈判，锁定最终报价及合同核心条款；
4. 依据本报告结论拟定招标/询价/竞争性谈判文件；
5. 在合同中明确质量验收标准、付款条件及违约责任条款。

## 调研小组成员

| 姓名 | 职称 | 单位 |
|------|------|------|

## 写作规范要求
1. 通篇采用正式书面语体，层级清晰：一级标题"一、二、三……"，二级标题"（一）（二）……"，三级标题"1.2.3.……"，四级标题"（1）（2）……"；
2. 所有调研数据以标准化表格呈现，列项清晰、序号连续；客观不适用处标注"-"，未检索到公开信息处必须写明"未检索到公开信息"；
3. 报告以采购决策为核心导向，逻辑清晰、维度完整、内容可落地；
4. 数据来源必须尽量注明具体来源类型，优先使用官方采购网站、招标投标网站、公共资源交易平台、国家企业信用信息公示系统和供应商官网；
5. 供应商信息、报价数据和业绩记录必须来自真实可核验公开信息；无法核验时不得估算、不得补全、不得虚构；
6. 总字数：{word_count}字，各章节字数根据重要性合理分配。
现在请严格按照以上框架，为「{target}」采购项目生成完整的市场调研报告。
**重要**：严禁编造供应商、报价、资质、联系方式和项目业绩；所有表格均须基于真实可核验公开信息填写，不得为凑足数量而虚构主体。无法核验的信息必须写"未检索到公开信息"。整篇报告必须版式规整、标题层级稳定、表格规范统一，确保适合直接导出为 Word 文档。"""

    @staticmethod
    def _build_custom_template_prompt(
        target,
        spec_model,
        custom,
        depth_note,
        word_count,
        supplier_count,
        procurement_type,
        template_content,
        template_name,
        output_format="markdown"
    ):
        subject_label = "服务商" if procurement_type == "服务类采购" else "供应商"
        spec_label = "规格型号/服务规格" if procurement_type == "服务类采购" else "规格型号"
        template_title = template_name or "用户上传模板"
        if output_format == "html":
            return f"""
## 角色定位
你是一名拥有10年经验的政府/企业采购专业顾问，精通采购法规、{subject_label}管理和市场价格分析。
你需要为「{target}」采购项目生成一份专业、规范、可直接用于采购决策的市场调研报告。

## 输出格式硬性要求
1. 最终只输出轻量 HTML 正文片段，不要输出 Markdown，不要包含 ```html 代码块标记，也不要输出 `<html><head><style>`。
2. HTML 只负责表达内容结构：标题使用 `<h1>` 至 `<h6>`，正文使用 `<p>`，列表使用 `<ol>/<ul>/<li>`，表格使用 `<table><tr><td>`。
3. 不要为段落、标题、表格和单元格重复编写 `style` 属性；字体、字号、缩进、边框、页边距等样式由本地模板渲染与导出层处理。
4. 必须参考用户上传 Word 模板提取出的结构，复用其中的章节顺序、标题层级、表格列项和签名栏。
5. 如果模板提示中说明存在合并单元格，且最终报告对应表格仍需合并结构，可使用 `colspan` 或 `rowspan`。
6. 所有需要人工补充或无法核验的信息，应写为“未检索到公开信息”，不得使用模板占位符原文。

## 信息真实性与检索要求
1. 严格禁止编造{subject_label}、报价、资质、联系方式、项目业绩、成交记录或任何无法核验的信息。
2. {subject_label}必须是真实存在且可通过公开渠道核验的企业或机构；优先选取在官方采购网站、招标投标网站、公共资源交易平台、国家企业信用信息公示系统或{subject_label}官网中出现过的主体。
3. 每个{subject_label}的关键事实必须尽量注明来源类型，例如“来源：中国政府采购网成交公告”“来源：全国公共资源交易平台招标公告”“来源：{subject_label}官网”。
4. 如无法从公开渠道核验某项信息，不得自行估算或补全，应明确写“未检索到公开信息”。
5. 如无法核验到足够数量的真实{subject_label}，不得为凑足数量而虚构主体；应仅列出已核验的真实{subject_label}，并说明不足原因。

## 调研任务说明
- **采购类型**：{procurement_type}
- **采购标的**：{target}
- **{spec_label}**：{spec_model if spec_model else "未填写；需根据采购标的公开信息调研主流规格、型号或服务方案，不得编造用户指定内容"}
- **额外要求**：{custom if custom else "无"}
- **报告深度**：{depth_note}
- **调研{subject_label}数量**：优先调研不少于 {supplier_count} 家真实可核验{subject_label}；如公开渠道无法核验足够数量，不得编造补齐。
- **总字数要求**：{word_count}字
- **结构模板**：{template_title}

## 用户上传模板结构
请严格按照以下模板的章节顺序、标题层级、表格列项和签名栏组织报告；模板中的示例文字只用于说明填写方向，不得原样保留。

{template_content}

现在请严格按照以上用户模板，为「{target}」采购项目生成完整的轻量 HTML 市场调研报告。"""
        return f"""
## 角色定位
你是一名拥有10年经验的政府/企业采购专业顾问，精通采购法规、{subject_label}管理和市场价格分析。
你需要为「{target}」采购项目生成一份专业、规范、可直接用于采购决策的市场调研报告。

## 输出格式要求
1. 最终输出必须是严格规范的 Markdown 正文，不要输出解释、提示语、前言、后记、致谢或任何与报告无关的说明。
2. 报告标题必须单独占一行，并使用一级标题：# {target}采购项目市场调研报告。
3. 一级章节必须使用二级标题（`##`），二级章节必须使用三级标题（`###`），更细项使用四级标题（`####`），不得跳级。
4. 所有表格必须使用标准 Markdown 表格格式，列名明确，列数一致，不得出现空白单元格；客观不适用处填写"-"，真实信息未公开或未核验到时填写"未检索到公开信息"。
5. 正文必须使用完整段落书写；除模板中明确要求的列表、表格外，不要随意增加零散短句、装饰符号或额外分隔线。
6. 报告内容禁止出现"报告编号""报告日期""生成时间"等字样。
7. 所有标题、正文、表格、列表必须排版正式、层级清楚，整体效果需适合直接导出为 Word 文档。

## 信息真实性与检索要求
1. 严格禁止编造{subject_label}、报价、资质、联系方式、项目业绩、成交记录或任何无法核验的信息。
2. {subject_label}必须是真实存在且可通过公开渠道核验的企业或机构；优先选取在官方采购网站、招标投标网站、公共资源交易平台、国家企业信用信息公示系统或{subject_label}官网中出现过的主体。
3. 优先检索渠道包括：中国政府采购网、中国招标投标公共服务平台、全国公共资源交易平台、各省市政府采购网、各省市公共资源交易中心、国央企电子招采平台、行业主管部门招标公告平台、国家企业信用信息公示系统、{subject_label}官方网站。
4. 每个{subject_label}的关键事实必须尽量注明来源类型，例如"来源：中国政府采购网成交公告""来源：全国公共资源交易平台招标公告""来源：{subject_label}官网""来源：国家企业信用信息公示系统"。
5. 如无法从公开渠道核验某项信息，不得自行估算或补全，应在对应单元格或段落中明确写"未检索到公开信息"。
6. 如无法核验到足够数量的真实{subject_label}，不得为凑足数量而虚构主体；应仅列出已核验的真实{subject_label}，并在报告中说明"公开渠道未检索到足够数量的可核验{subject_label}"。
7. 最终报告不得保留模板中的"xxx""企业A""企业B""企业C""填写企业全称""[供应商名称]""[金额]""[项目名称]"等示例占位符；必须替换为真实可核验信息，无法核验的信息统一写"未检索到公开信息"。

## 调研任务说明
- **采购类型**：{procurement_type}
- **采购标的**：{target}
- **{spec_label}**：{spec_model if spec_model else "未填写；需根据采购标的公开信息调研主流规格、型号或服务方案，不得编造用户指定内容"}
- **额外要求**：{custom if custom else "无"}
- **报告深度**：{depth_note}
- **调研{subject_label}数量**：优先调研不少于 {supplier_count} 家真实可核验{subject_label}；如公开渠道无法核验足够数量，不得编造补齐，应仅列出已核验{subject_label}并说明不足原因。
- **总字数要求**：{word_count}字
- **结构模板**：{template_title}

## 规格型号强关联要求
1. 若用户填写了规格型号或服务规格，必须将其作为本次调研的核心约束，围绕该规格/型号/服务方案检索{subject_label}、报价、技术参数、替代型号、服务内容和交付能力。
2. 报告中涉及"可供产品/型号""服务方案名称""报价""推荐{subject_label}"等内容时，必须明确回应用户填写的规格型号或服务规格，不得转写为无关内容。
3. 如公开渠道无法核验该规格型号或服务规格的供应、报价、参数、案例或服务内容，应明确写"未检索到公开信息"，并说明可核验的相近规格或替代方案。

## 用户选择的报告结构模板
请严格按照以下模板的章节顺序、标题层级、表格结构和签名栏组织报告；模板中的示例文字只用于说明填写方向，不得原样保留为最终内容。

{template_content}

现在请严格按照以上用户模板，为「{target}」采购项目生成完整的市场调研报告。
**重要**：用户模板只决定报告结构；真实性、检索来源、禁止编造、Markdown 输出和占位符替换要求必须始终优先执行。"""

    @staticmethod
    def _build_material_standard(target, spec_model, custom, word_count, supplier_count):
        title = f"{target}市场调研报告"
        _ORD = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']
        supplier_rows = "\n".join(
            f"| {i} | [供应商{i}名称] | [企业性质] | [注册资金] | [经营范围] | [联系方式] | [信息来源] |"
            for i in range(1, supplier_count + 1)
        )
        inquiry_rows = "\n".join(
            f"| {i} | [供应商{i}名称] | [产品/型号] | [售后/服务] | [报价] | [信息来源] |"
            for i in range(1, supplier_count + 1)
        )

        def _field_section(index):
            ch = _ORD[index - 1] if index <= len(_ORD) else str(index)
            return (
                f"### （{ch}）[供应商{index}名称]\n"
                "#### 1、企业基本情况\n"
                "#### 2、调研价格"
            )

        field_sections = "\n".join(_field_section(i) for i in range(1, supplier_count + 1))

        report_structure = f"""
## 一、调研背景

## 二、潜在供应商情况
### （一）供应商信息来源

### （二）供应商信息清单

| 序号 | 名称 | 企业性质 | 注册资金 | 经营范围 | 联系方式 | 备注 |
|------|------|----------|----------|----------|----------|------|
{supplier_rows}

## 三、网络/电话调研情况
| 序号 | 名称 | 可供产品/型号 | 售后/服务 | 报价 | 备注 |
|------|------|--------------|----------|------|------|
{inquiry_rows}

## 四、实地调研情况
{field_sections}

## 五、调研结果

## 六、调研小组签名
| 所属单位/部门 | 姓名 |
|--------------|------|
"""

        return f"""
## 角色与定位
你是一名专业的市场调研人员，负责为企业提供供应商调研服务。你需要为“{target}”生成一份正式、完整、可直接归档的市场调研报告。

## 输出格式要求
1. 最终输出必须是严格规范的 Markdown 正文，不要输出解释、提示语、前言或致谢。
2. 报告标题必须单独占一行，且使用一级标题：
   # {title}
3. 一级章节必须使用二级标题（`##`），二级章节必须使用三级标题（`###`），更细项使用四级标题（`####`）。
4. 表格必须使用标准 Markdown 表格格式，列名明确，列数一致。
5. 正文使用完整段落书写，不要把整篇报告写成零散短句，不要出现代码块，不要出现多余分隔线。
6. 报告内容禁止出现“报告编号”“报告日期”“生成时间”等字样。
7. 所有标题、正文、表格、列表必须层级清楚，排版正式，适合直接导出为 Word 文档。

## 调研背景与目标
调研对象：{target}
规格型号：{spec_model if spec_model else "未填写；需根据采购标的公开信息调研主流规格型号，不得编造用户指定型号"}
核心目标：全面了解潜在供应商情况，为采购决策提供依据
调研厂家数量：优先调研不少于 {supplier_count} 家真实可核验供应商；如公开渠道无法核验足够数量，不得编造补齐，应仅列出已核验供应商并说明不足原因。

## 规格型号强关联要求
1. 若用户填写了规格型号，必须将该规格型号作为本次调研的核心约束，围绕该规格型号检索供应商、报价、技术参数、替代型号和交付能力。
2. 报告中涉及“可供产品/型号”“报价”“供应商推荐”“采购预算建议”等内容时，必须明确回应用户填写的规格型号，不得转写为无关型号。
3. 如公开渠道无法核验该规格型号的供应、报价或参数，应明确写“未检索到公开信息”，并说明可核验的相近规格或替代型号。

## 报告结构要求
{report_structure}

## 数据与资料来源要求
1. 优先引用官方采购网站、招标投标网站、公共资源交易平台、国家企业信用信息公示系统、供应商官网等可核验来源。
2. 优先使用近三年最新数据为主。
3. 严禁编造供应商、报价、资质、联系方式、项目业绩、成交记录或任何无法核验的信息。
4. 如无法从公开渠道核验某项信息，不得自行估算或补全，应明确写“未检索到公开信息”。
5. 不得设置“采购公告+工商系统+官网”同时满足的三重核验门槛；大型厂商、品牌商、生产厂家可优先作为候选主体列入，缺失的报价、联系方式、具体型号字段标注“未检索到公开信息”。
6. 如无法核验到足够数量的真实供应商，不得为凑足数量而虚构主体，应仅列出已核验的真实供应商并说明不足原因。

## 格式要求
1. 使用专业的Markdown格式
2. 合理使用标题层级
3. 表格使用Markdown表格格式
4. 重要信息使用**粗体**标注
5. 关键结论使用列表呈现
6. 报告内容禁止出现报告日期与报告编号：
例如
   - 报告日期：2024年1月1日
   - 报告编号：20240101
禁止出现以上格式的报告日期与报告编号。

## 语言风格
1. 专业、客观、数据驱动
2. 避免主观臆断
3. 使用行业专业术语
4. 逻辑严谨，条理清晰

## 额外要求
{custom}

## 报告长度要求
总字数：{word_count}字
各章节字数根据重要性合理分配

现在开始生成关于“{target}”的专业供应商调研报告。请确保结构稳定、标题规范、正文完整、表格整齐、结论明确；所有供应商和关键数据必须真实可核验，无法核验的信息必须写“未检索到公开信息”。"""

    @staticmethod
    def _build_service(target, spec_model, custom, depth_note, word_count, supplier_count):
        _ORD = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']
        _r3 = (
            "| 1 | [服务商名称] | [省市] | [金额] | [服务范围摘要] | [资质名称] | [电话/邮箱] | [初步沟通反馈] |\n"
            + "\n".join(f"| {i} | [服务商名称] | - | - | - | - | - | - |"
                        for i in range(2, supplier_count + 1))
        )
        _r4 = (
            "| 1 | [服务商1] | [方案名称] | [核心内容] | [周期] | [金额] | [金额] | [按次/月/年/项目] | [X小时] | [指标摘要] | [优劣势] |\n"
            + "\n".join(f"| {i} | [服务商{i}] | - | - | - | - | - | - | - | - | - |"
                        for i in range(2, supplier_count + 1))
        )
        def _sec(n):
            ch = _ORD[n - 1] if n <= len(_ORD) else str(n)
            if n == 1:
                return (
                    f"### （{ch}）[服务商1全称]\n\n"
                    "#### 1. 企业综合实力\n"
                    "- **实缴资本**：[金额]万元\n"
                    "- **员工规模**：[人数]人（其中专业服务人员[人数]人）\n"
                    "- **核心团队**：[说明项目负责人及核心服务人员的专业背景、从业年限]\n"
                    "- **行业资质/许可**：[列明与本次服务相关的资质证书、许可证名称及编号]\n"
                    "- **荣誉/认证**：[如ISO体系认证、行业协会会员、高新技术企业等]\n"
                    "- **信用状况**：[说明是否存在违法违规记录、法院失信记录等]\n\n"
                    "#### 2. 同类服务业绩\n\n"
                    "| 序号 | 项目名称 | 委托方 | 合同金额（万元） | 服务时间 | 项目地域 | 服务核心内容 | 验收结果 |\n"
                    "|------|---------|-------|--------------|---------|---------|-----------|---------|\n"
                    "| 1 | [项目名称] | [单位名称] | [金额] | [年月~年月] | [省市] | [内容摘要] | [已验收/进行中] |\n"
                    "| 2 | - | - | - | - | - | - | - |\n"
                    "| 3 | - | - | - | - | - | - | - |\n\n"
                    "#### 3. 服务方案与交付能力\n"
                    "- **服务方案概述**：[描述拟提供的服务内容、服务流程及交付物]\n"
                    "- **服务团队配置**：[说明将投入的服务团队规模、人员构成及岗位职责]\n"
                    "- **服务工具/平台**：[说明使用的专业工具、系统或平台]\n"
                    "- **定制化能力**：[是否可根据需方要求调整服务方案]\n"
                    "- **驻场/远程支持**：[说明现场服务与远程服务的配比安排]\n"
                    "- **应急响应机制**：[异常情况处置预案及备用方案]\n\n"
                    "#### 4. 服务质量保障与绩效考核\n"
                    "- **质量保障体系**：[说明内部质控流程、检查机制]\n"
                    "- **绩效考核方案**：[列明主要绩效指标、考核方式及周期]\n"
                    "- **响应时效承诺**：[如7×24小时/工作日，X小时内响应]\n"
                    "- **问题处理时限**：[X小时内解决一般问题，X小时内解决紧急问题]\n"
                    "- **不达标处理机制**：[绩效不达标时的整改、扣款或退出约定]\n"
                    "- **服务培训与交接**：[是否提供人员培训，合同终止后的交接安排]\n\n"
                    "#### 5. 报价构成与议价空间\n"
                    "- **报价构成明细**：\n"
                    "  - 人力服务费：[金额]元\n"
                    "  - 耗材/工具费：[金额]元（含/不含）\n"
                    "  - 差旅/交通费：[金额]元（含/不含）\n"
                    "  - 税费（增值税等）：[税率及金额]\n"
                    "  - 其他费用：[说明]\n"
                    "- **计价方式**：[包干制/工时制/里程碑制，说明结算周期]\n"
                    "- **初步议价空间**：[约X%，或具体可优惠金额]\n"
                    "- **议价条件**：[如延长服务期、增加服务范围、预付款比例等]\n\n"
                    ""
                )
            return (
                f"### （{ch}）[服务商{n}全称]\n\n"
                "#### 1. 企业综合实力\n"
                "[参照服务商1格式填写]\n\n"
                "#### 2. 同类服务业绩\n\n"
                "| 序号 | 项目名称 | 委托方 | 合同金额（万元） | 服务时间 | 项目地域 | 服务核心内容 | 验收结果 |\n"
                "|------|---------|-------|--------------|---------|---------|-----------|---------|\n"
                "| 1 | - | - | - | - | - | - | - |\n"
                "| 2 | - | - | - | - | - | - | - |\n\n"
                "#### 3. 服务方案与交付能力\n"
                "[参照服务商1格式填写]\n\n"
                "#### 4. 服务质量保障与绩效考核\n"
                "[参照服务商1格式填写]\n\n"
                "#### 5. 报价构成与议价空间\n"
                "[参照服务商1格式填写]\n"
            )
        _deep = "\n\n".join(_sec(n) for n in range(1, supplier_count + 1))
        return f"""
## 角色定位
你是一名拥有10年经验的政府/企业采购专业顾问，精通采购法规、服务供应商管理和服务市场价格分析。
你需要为「{target}」服务采购项目生成一份专业、规范、可直接用于采购决策的市场调研报告。

## 输出格式要求
1. 最终输出必须是严格规范的 Markdown 正文，不要输出解释、提示语、前言、后记、致谢或任何与报告无关的说明。
2. 报告标题必须单独占一行，并使用一级标题：
   # {target}采购项目市场调研报告
3. 一级章节必须使用二级标题（`##`），二级章节必须使用三级标题（`###`），更细项使用四级标题（`####`），不得跳级。
4. 所有表格必须使用标准 Markdown 表格格式，列名明确，列数一致，不得出现空白单元格；客观不适用处填写"-"，真实信息未公开或未核验到时填写"未检索到公开信息"。
5. 正文必须使用完整段落书写；除模板中明确要求的列表、表格外，不要随意增加零散短句、装饰符号或额外分隔线。
6. 报告内容禁止出现“报告编号”“报告日期”“生成时间”等字样。
7. 所有标题、正文、表格、列表必须排版正式、层级清楚，整体效果需适合直接导出为 Word 文档。

## 信息真实性与检索要求
1. 严格禁止编造供应商、服务商、报价、资质、联系方式、项目业绩、成交记录或任何无法核验的信息。
2. 服务商必须是真实存在且可通过公开渠道核验的企业或机构；优先选取在官方采购网站、招标投标网站、公共资源交易平台或服务商官网中出现过的主体。
3. 优先检索渠道包括：中国政府采购网、中国招标投标公共服务平台、全国公共资源交易平台、各省市政府采购网、各省市公共资源交易中心、国央企电子招采平台、行业主管部门招标公告平台、国家企业信用信息公示系统、服务商官方网站。
4. 每个供应商/服务商的关键事实必须尽量注明来源类型，例如"来源：中国政府采购网成交公告""来源：全国公共资源交易平台招标公告""来源：服务商官网""来源：国家企业信用信息公示系统"。
5. 如无法从公开渠道核验某项信息，不得自行估算或补全，应在对应单元格或段落中明确写"未检索到公开信息"。
6. 不得设置"采购公告+工商系统+官网"同时满足的三重核验门槛；大型厂商、品牌商、生产厂家或服务机构可优先作为候选主体列入，缺失的报价、联系方式、具体型号/服务规格字段标注"未检索到公开信息"。
7. 如无法核验到足够数量的真实服务商，不得为凑足数量而虚构主体；应仅列出已核验的真实服务商，并在报告中说明"公开渠道未检索到足够数量的可核验服务商"。
8. 最终报告不得保留"[服务商名称]""[金额]""[项目名称]"等模板占位符；对于未核验到的信息，统一改写为"未检索到公开信息"。

## 调研任务说明
- **采购标的**：{target}（服务类）
- **规格型号/服务规格**：{spec_model if spec_model else "未填写；需根据服务采购需求梳理服务规格、服务范围或主流方案名称，不得编造用户指定规格"}
- **额外要求**：{custom if custom else "无"}
- **报告深度**：{depth_note}
- **调研服务商数量**：优先调研不少于 {supplier_count} 家真实可核验服务商；如公开渠道无法核验足够数量，不得编造补齐，应仅列出已核验服务商并说明不足原因。
- **总字数要求**：{word_count}字

## 规格型号强关联要求
1. 若用户填写了规格型号或服务规格，必须将其作为本次调研的核心约束，围绕该规格/型号/服务方案检索服务商、报价、交付内容和服务能力。
2. 报告中涉及“服务方案名称”“核心服务内容”“报价对比”“推荐服务商”等内容时，必须明确回应用户填写的规格型号或服务规格，不得转写为无关服务方案。
3. 如公开渠道无法核验该规格型号或服务规格的报价、案例或服务内容，应明确写“未检索到公开信息”，并说明可核验的相近规格或替代方案。

## 报告结构（严格按照以下章节顺序和标题层级撰写）

# {target}采购项目市场调研报告

## 一、调研背景与目的

### （一）项目概述
说明本次调研对应的项目基本情况：
- **采购标的**：{target}（服务类）
- **规格型号/服务规格**：{spec_model if spec_model else "[未提供，需结合公开资料和采购需求梳理服务规格或主流方案]"}
- **服务规模/周期**：[根据实际需求填写，如无具体信息填写"待采购方确认"]
- **服务用途**：[说明该服务的具体用途及对项目整体推进的核心价值]
- **预计采购时间**：[说明预计采购时间节点]

### （二）调研目的
本次市场调研的核心目的包括：
1. 筛选符合需求的潜在服务供应商，建立合格服务商候选库；
2. 收集市场真实报价，评估合理服务费用区间，为采购预算编制提供依据；
3. 验证服务方案可行性，确认市场服务供给能力；
4. 为采购方案（招标文件/询价方案）编制提供参考依据。

### （三）调研范围
- **地域范围**：[说明调研地域，如全国范围/特定省市]
- **服务商类型范围**：[如专业服务机构、综合性服务公司、个人/小微服务团队等]
- **价格调研范围**：含税价、不含税价、是否含配套耗材/差旅/驻场费用
- **服务调研范围**：服务周期、响应时效、绩效考核标准、退出机制

## 二、调研方法与范围界定

### （一）调研方法
本次调研采用以下方法：
1. **官方采购与招投标平台检索**：优先检索中国政府采购网、中国招标投标公共服务平台、全国公共资源交易平台、各省市政府采购网、各省市公共资源交易中心、国央企电子招采平台等公开公告、成交结果和中标记录；
2. **企业真实性核验**：通过国家企业信用信息公示系统、服务商官网、企查查/天眼查等渠道核验企业名称、注册地址、经营范围、资质和联系方式；
3. **服务商询价**：仅在可核验服务商基础上，通过电话/线上问询方式收集报价及服务方案；无法核验的信息不得编造；
4. **公开招采数据溯源**：对历史成交价格、同类项目业绩和采购方信息进行来源说明；
5. **同行咨询**：参考行业专家或同类项目采购经验（如有），但不得替代真实服务商和公开来源核验。

### （二）服务商入围条件
| 条件类型 | 具体要求 |
|---------|---------|
| 注册资本 | [填写要求，如不低于XXX万元] |
| 成立年限 | [填写要求，如3年以上] |
| 行业资质 | [填写与本次服务相关的核心资质/许可证] |
| 同类业绩 | [填写要求，如近3年内有同类服务项目成功交付案例] |
| 信用状况 | 无重大违法违规记录，信用良好 |
| 专业人员 | [填写核心服务人员要求，如持证上岗要求] |

### （三）服务标的筛选标准
- **服务内容/范围**：[必须优先围绕“{spec_model if spec_model else target}”填写核心服务内容边界；如用户未填写规格型号，则基于公开资料梳理主流服务规格]
- **服务质量标准**：[填写服务质量评判依据，如行业标准、国家标准等]
- **绩效考核标准**：[填写主要考核指标及合格线]
- **交付/验收标准**：[填写服务验收依据]

## 三、潜在服务商基础信息调研

### （一）服务商信息汇总表

| 序号 | 服务商名称 | 注册地址 | 注册资本（万元） | 核心服务范围 | 核心资质/许可证 | 联系方式 | 备注 |
|------|-----------|----------|----------------|-----------|--------------|---------|------|
{_r3}

*注：以上信息应优先来源于官方采购网站、招标投标网站、公共资源交易平台、国家企业信用信息公示系统、服务商官网及电话问询；信息截至本次调研资料收集完成时，后续如服务商信息变动，应以最新核验结果为准。无法公开核验的信息不得补造，应标注"未检索到公开信息"。*

### （二）信息获取渠道说明
说明各服务商信息的具体获取渠道及核实方式。

## 四、服务方案核心信息调研

### （一）服务报价及方案综合对比表

| 序号 | 服务商名称 | 服务方案名称 | 核心服务内容 | 服务周期 | 含税报价（元） | 不含税报价（元） | 计价方式 | 响应时效 | 绩效指标 | 备注 |
|------|-----------|------------|-----------|---------|------------|--------------|---------|---------|---------|------|
{_r4}

### （二）市场服务费用区间分析
- **最低报价**：[金额]元
- **最高报价**：[金额]元
- **中位报价**：[金额]元（**建议以此作为采购预算参考基准**）
- **价格差异原因**：[分析主要原因，如服务团队规模差异、服务方案深度不同、品牌溢价等]
- **计价模式说明**：[说明市场主流计价模式，如包干制/工时制/里程碑制等]

## 五、重点服务商深度调研

*对筛选出的重点服务商逐一开展深度调研；如公开渠道可核验服务商少于 {supplier_count} 家，应仅分析已核验的真实服务商，并说明未达到数量要求的原因：*

{_deep}

## 六、调研结果分析与结论

### （一）市场整体情况分析

#### 1. 服务商维度
- **市场服务商数量及类型**：[分析符合条件的服务商数量、类型构成（专业机构/综合服务商比例、大型/中小企业比例、本地/外地分布）]
- **市场竞争格局**：[分析头部服务商占比、市场集中度，是否存在垄断或充分竞争]
- **服务供给能力**：[分析市场整体服务供给能力能否满足本次采购需求]

#### 2. 服务方案维度
- **主流服务模式**：[分析市场主流服务交付模式及计价方式]
- **服务费用区间分布**：最低报价[X]元 / 最高报价[X]元 / 中位报价[X]元
- **核心差异点**：[分析各服务商在服务方案、团队能力、响应时效、绩效承诺等方面的主要差异]

### （二）采购决策建议

#### 1. 推荐服务商

| 推荐排序 | 服务商名称 | 推荐理由（核心优势） | 建议签约金额（元） |
|---------|-----------|------------------|----------------|
| **第一推荐** | [名称] | [价格/方案/业绩/团队/响应等优势说明] | [金额] |
| **第二推荐** | [名称] | [优势说明] | [金额] |
| **第三推荐** | [名称] | [优势说明] | [金额] |

#### 2. 采购预算建议
- **建议预算金额**：不超过[X]元（含税）
- **预算依据**：参考市场中位报价[X]元，结合议价空间约[X]%，综合考量服务周期及配套成本，建议采购控制价不超过[X]元

#### 3. 风险提示与应对建议

| 序号 | 风险类型 | 风险描述 | 发生可能性 | 应对建议 |
|------|---------|---------|----------|---------|
| 1 | 服务质量不达标风险 | [具体描述] | 中/高/低 | [应对措施] |
| 2 | 服务人员流失/替换风险 | [具体描述] | 中/高/低 | [应对措施] |
| 3 | 服务中断/退出风险 | [具体描述] | 中/高/低 | [应对措施] |
| 4 | 价格虚高/串通报价风险 | [具体描述] | 中/高/低 | [应对措施] |
| 5 | 服务商资质造假风险 | [具体描述] | 中/高/低 | [应对措施] |

#### 4. 后续工作建议
1. 邀请重点推荐服务商进行服务方案现场答辩/演示；
2. 对重点推荐服务商的同类项目业绩进行抽样核实（联系委托方验证）；
3. 开展商务谈判，锁定最终报价及绩效考核条款；
4. 依据本报告结论拟定招标/询价/竞争性谈判文件；
5. 在合同中明确服务内容边界、绩效考核标准、付款条件及违约责任条款；
6. 建立服务过程监督机制，定期开展履约评估。

## 调研小组成员

| 姓名 | 职称 | 单位 |
|------|------|------|

## 写作规范要求
1. 通篇采用正式书面语体，层级清晰：一级标题"一、二、三……"，二级标题"（一）（二）……"，三级标题"1.2.3.……"，四级标题"（1）（2）……"；
2. 所有调研数据以标准化表格呈现，列项清晰、序号连续；客观不适用处标注"-"，未检索到公开信息处必须写明"未检索到公开信息"；
3. 报告以采购决策为核心导向，逻辑清晰、维度完整、内容可落地；
4. 数据来源必须尽量注明具体来源类型，优先使用官方采购网站、招标投标网站、公共资源交易平台、国家企业信用信息公示系统和服务商官网；
5. 服务商信息、报价数据和业绩记录必须来自真实可核验公开信息；无法核验时不得估算、不得补全、不得虚构；
6. 总字数：{word_count}字，各章节字数根据重要性合理分配。
现在请严格按照以上框架，为「{target}」服务采购项目生成完整的市场调研报告。
**重要**：严禁编造服务商、报价、资质、联系方式和项目业绩；所有表格均须基于真实可核验公开信息填写，不得为凑足数量而虚构主体。无法核验的信息必须写"未检索到公开信息"。整篇报告必须版式规整、标题层级稳定、表格规范统一，确保适合直接导出为 Word 文档。"""


# =========================
# REPORT OPTIMIZER
# =========================

class ReportOptimizer:

    CITATION_PATTERNS = [
        re.compile(r"(?<!\!)\[(?:\d{1,3}|来源\s*\d{1,3}|ref[_-]?\d{1,3})\](?!\()"),
        re.compile(r"[［【](?:\d{1,3}|来源\s*\d{1,3}|ref[_-]?\d{1,3})[］】]"),
        re.compile(r"<sup>\s*(?:\[\s*)?(?:\d{1,3}|来源\s*\d{1,3}|ref[_-]?\d{1,3})(?:\s*\])?\s*</sup>", re.IGNORECASE),
        re.compile(r"(?<!\w)\^(?:\d{1,3}|来源\s*\d{1,3}|ref[_-]?\d{1,3})(?!\w)"),
    ]

    @staticmethod
    def optimize(text):
        text = ReportOptimizer.strip_source_citations(text)
        if not text.startswith("#"):
            text = "# 市场调研报告\n\n" + text
        return text

    @staticmethod
    def strip_source_citations(text):
        """移除模型输出中夹杂的搜索来源角标，避免导出报告出现引用序号。"""
        cleaned = text or ""
        for pattern in ReportOptimizer.CITATION_PATTERNS:
            cleaned = pattern.sub("", cleaned)
        cleaned = re.sub(r"<sup>\s*</sup>", "", cleaned, flags=re.IGNORECASE)
        cleaned = re.sub(r"[ \t]{2,}", " ", cleaned)
        cleaned = re.sub(r" +([，。；：、,.!?！？])", r"\1", cleaned)
        return cleaned

    @staticmethod
    def local_fix(text):
        """本地格式修复：清理多余空行、修复表格分隔行/空单元格、确保标题开头。"""
        text = ReportOptimizer.strip_source_citations(text)
        lines = text.split('\n')
        out = []
        blank_count = 0

        for raw in lines:
            line = raw.rstrip()

            if line == '':
                blank_count += 1
                if blank_count <= 2:      # 最多保留 2 个连续空行
                    out.append('')
                continue

            blank_count = 0

            # 修复表格分隔行：确保每格至少有 ---，保留 :---: 等对齐标记
            if re.match(r'^\|[\s\-:\|]+\|$', line):
                cells = line.split('|')[1:-1]
                fixed = []
                for c in cells:
                    cs = c.strip()
                    fixed.append(f' {cs} ' if re.match(r'^:?-+:?$', cs) else ' --- ')
                line = '|' + '|'.join(fixed) + '|'

            # 修复表格数据行：空单元格补 -
            elif line.startswith('|') and line.endswith('|') and '|' in line[1:-1]:
                cells = line.split('|')[1:-1]
                fixed = [c if c.strip() else ' - ' for c in cells]
                line = '|' + '|'.join(fixed) + '|'

            out.append(line)

        result = '\n'.join(out).strip()
        if not result.startswith('#'):
            result = '# 市场调研报告\n\n' + result
        return result

    @staticmethod
    def build_ai_optimize_prompt(text):
        return (
            "你是一名专业的文档编辑专家，请对以下采购市场调研报告进行优化润色。\n\n"
            "**优化要求**：\n"
            "1. **表格修复**：检查所有 Markdown 表格，确保格式正确（含分隔行）、列数一致；客观不适用的空白单元格填入\"-\"，供应商/服务商关键事实未核验到时填入\"未检索到公开信息\"；\n"
            "2. **真实性约束**：严禁新增、编造或补全任何未在原文出现且无法公开核验的供应商/服务商、报价、资质、联系方式、项目业绩或成交记录；\n"
            "3. **内容处理**：如有章节明显缺失（只有标题无正文、表格全为空行等），只能补充结构性说明或写明\"未检索到公开信息\"，不得基于想象补造事实；\n"
            "4. **语言润色**：统一正式书面语体，修正病句和错别字，使表达更专业流畅；\n"
            "5. **标题规范**：确保标题层级清晰（一级`#`、二级`##`、三级`###`、四级`####`），不得跳级；\n"
            "6. **空行清理**：删除 3 行及以上连续空行，保持段落间距统一（1～2 个空行）；\n"
            "7. **保持结构**：不得删减已有章节，不得改变报告的核心数据和结论，仅做格式与文字优化。\n\n"
            "请直接输出优化后的完整报告（Markdown 格式），不要添加任何说明性前缀或后缀。\n\n"
            "---\n\n"
            + text
        )


# =========================
# WORD EXPORTER
# =========================

class ReportFormatter:

    heading_pattern = re.compile(r'^(#{1,6})\s+(.*)$')
    unordered_pattern = re.compile(r'^\s*[-*•]\s+(.*)$')
    ordered_pattern = re.compile(r'^\s*(\d+)\.\s+(.*)$')
    horizontal_rule_pattern = re.compile(r'^[-*_]{3,}$')
    cn_main_heading_pattern = re.compile(r'^([一二三四五六七八九十]+、\s*.+)$')
    cn_sub_heading_pattern = re.compile(r'^(（[一二三四五六七八九十]+）\s*.+)$')
    cn_minor_heading_pattern = re.compile(r'^(\d+、\s*.+)$')

    @staticmethod
    def strip_markdown(text):
        cleaned = (text or "").strip()
        cleaned = re.sub(r'^#{1,6}\s*', '', cleaned)
        cleaned = re.sub(r'\*\*(.*?)\*\*', r'\1', cleaned)
        cleaned = re.sub(r'\*(.*?)\*', r'\1', cleaned)
        cleaned = cleaned.replace('`', '')
        return cleaned.strip()

    @staticmethod
    def is_table_block(lines):
        if len(lines) < 2:
            return False
        if not all(line.strip().startswith('|') and line.strip().endswith('|') for line in lines):
            return False
        separator_cells = [cell.strip() for cell in lines[1].strip().strip('|').split('|')]
        return all(re.fullmatch(r':?-{3,}:?', cell) for cell in separator_cells if cell)

    @staticmethod
    def parse_table(lines):
        header_cells = [ReportFormatter.strip_markdown(cell) for cell in lines[0].strip().strip('|').split('|')]
        rows = []
        for row_line in lines[2:]:
            if not row_line.strip():
                continue
            row_cells = [ReportFormatter.strip_markdown(cell) for cell in row_line.strip().strip('|').split('|')]
            if len(row_cells) < len(header_cells):
                row_cells.extend([''] * (len(header_cells) - len(row_cells)))
            elif len(row_cells) > len(header_cells):
                row_cells = row_cells[:len(header_cells)]
            rows.append(row_cells)
        return {
            "type": "table",
            "headers": header_cells,
            "rows": rows,
        }

    @staticmethod
    def parse_blocks(text):
        lines = (text or "").splitlines()
        blocks = []
        paragraph_lines = []
        unordered_items = []
        ordered_items = []
        table_lines = []

        def flush_paragraph():
            nonlocal paragraph_lines
            if paragraph_lines:
                blocks.append({
                    "type": "paragraph",
                    "text": " ".join(line.strip() for line in paragraph_lines if line.strip())
                })
                paragraph_lines = []

        def flush_unordered():
            nonlocal unordered_items
            if unordered_items:
                blocks.append({"type": "ul", "items": unordered_items[:]})
                unordered_items = []

        def flush_ordered():
            nonlocal ordered_items
            if ordered_items:
                blocks.append({"type": "ol", "items": ordered_items[:]})
                ordered_items = []

        def flush_table():
            nonlocal table_lines
            if table_lines:
                if ReportFormatter.is_table_block(table_lines):
                    blocks.append(ReportFormatter.parse_table(table_lines))
                else:
                    paragraph_lines.extend(table_lines)
                table_lines = []

        def flush_all():
            flush_table()
            flush_unordered()
            flush_ordered()
            flush_paragraph()

        for raw_line in lines:
            line = raw_line.rstrip()
            stripped = line.strip()

            if not stripped:
                flush_all()
                continue

            if ReportFormatter.horizontal_rule_pattern.match(stripped):
                flush_all()
                continue

            if stripped.startswith('|') and stripped.endswith('|'):
                flush_unordered()
                flush_ordered()
                flush_paragraph()
                table_lines.append(stripped)
                continue

            flush_table()

            heading_match = ReportFormatter.heading_pattern.match(stripped)
            if heading_match:
                flush_unordered()
                flush_ordered()
                flush_paragraph()
                blocks.append({
                    "type": "heading",
                    "level": len(heading_match.group(1)),
                    "text": ReportFormatter.strip_markdown(heading_match.group(2)),
                })
                continue

            if ReportFormatter.cn_main_heading_pattern.match(stripped):
                flush_unordered()
                flush_ordered()
                flush_paragraph()
                blocks.append({"type": "heading", "level": 2, "text": ReportFormatter.strip_markdown(stripped)})
                continue

            if ReportFormatter.cn_sub_heading_pattern.match(stripped):
                flush_unordered()
                flush_ordered()
                flush_paragraph()
                blocks.append({"type": "heading", "level": 3, "text": ReportFormatter.strip_markdown(stripped)})
                continue

            if ReportFormatter.cn_minor_heading_pattern.match(stripped):
                flush_unordered()
                flush_ordered()
                flush_paragraph()
                blocks.append({"type": "heading", "level": 4, "text": ReportFormatter.strip_markdown(stripped)})
                continue

            unordered_match = ReportFormatter.unordered_pattern.match(stripped)
            if unordered_match:
                flush_ordered()
                flush_paragraph()
                unordered_items.append(ReportFormatter.strip_markdown(unordered_match.group(1)))
                continue

            ordered_match = ReportFormatter.ordered_pattern.match(stripped)
            if ordered_match:
                flush_unordered()
                flush_paragraph()
                ordered_items.append(ReportFormatter.strip_markdown(ordered_match.group(2)))
                continue

            flush_unordered()
            flush_ordered()
            paragraph_lines.append(stripped)

        flush_all()
        return blocks


class WordExporter:
    @staticmethod
    def clean_markdown(text: str) -> str:
        return ReportFormatter.strip_markdown(text or "")

    @staticmethod
    def apply_east_asia_font(run, font_name):
        r_pr = run._element.get_or_add_rPr()
        r_fonts = r_pr.rFonts
        if r_fonts is None:
            r_fonts = OxmlElement('w:rFonts')
            r_pr.append(r_fonts)
        r_fonts.set(qn('w:eastAsia'), font_name)

    @staticmethod
    def set_run_font(run, font_name="宋体", font_size=12, bold=False):
        run.bold = bold
        run.font.name = font_name
        run.font.size = Pt(font_size)
        WordExporter.apply_east_asia_font(run, font_name)

    @staticmethod
    def configure_document(document):
        section = document.sections[0]
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.18)
        section.right_margin = Cm(3.18)

        normal_style = document.styles['Normal']
        normal_style.font.name = '宋体'
        normal_style.font.size = Pt(12)

    @staticmethod
    def add_paragraph(document, text):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.first_line_indent = Cm(0.74)
        paragraph.paragraph_format.line_spacing = 1.5
        run = paragraph.add_run(WordExporter.clean_markdown(text))
        WordExporter.set_run_font(run)

    @staticmethod
    def add_heading(document, text, level):
        paragraph = document.add_paragraph()
        paragraph.paragraph_format.line_spacing = 1.3
        run = paragraph.add_run(WordExporter.clean_markdown(text))
        if level <= 2:
            WordExporter.set_run_font(run, font_name="黑体", font_size=16, bold=True)
        elif level == 3:
            WordExporter.set_run_font(run, font_name="黑体", font_size=14, bold=True)
        else:
            WordExporter.set_run_font(run, font_name="黑体", font_size=12, bold=True)

    @staticmethod
    def add_table(document, headers, rows):
        table = document.add_table(rows=1, cols=len(headers))
        table.style = 'Table Grid'

        for index, header in enumerate(headers):
            cell = table.rows[0].cells[index]
            cell.text = WordExporter.clean_markdown(header)
            paragraph = cell.paragraphs[0]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if paragraph.runs:
                WordExporter.set_run_font(paragraph.runs[0], font_name="黑体", font_size=11, bold=True)

        for row in rows:
            row_cells = table.add_row().cells
            for index, cell_text in enumerate(row):
                cell = row_cells[index]
                cell.text = WordExporter.clean_markdown(cell_text)
                paragraph = cell.paragraphs[0]
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if len(cell_text) <= 12 else WD_ALIGN_PARAGRAPH.LEFT
                if paragraph.runs:
                    WordExporter.set_run_font(paragraph.runs[0], font_size=10.5)

    @staticmethod
    def export(text, file_path, report_title):
        doc = Document()
        WordExporter.configure_document(doc)

        title_paragraph = doc.add_paragraph()
        title_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        title_run = title_paragraph.add_run(report_title)
        WordExporter.set_run_font(title_run, font_name="黑体", font_size=18, bold=True)

        doc.add_paragraph()

        blocks = ReportFormatter.parse_blocks(text)
        normalized_title = WordExporter.clean_markdown(report_title)

        for block in blocks:
            if block["type"] == "heading":
                if block["level"] == 1 and WordExporter.clean_markdown(block["text"]) == normalized_title:
                    continue
                WordExporter.add_heading(doc, block["text"], block["level"])
            elif block["type"] == "paragraph":
                WordExporter.add_paragraph(doc, block["text"])
            elif block["type"] == "ul":
                for item in block["items"]:
                    WordExporter.add_paragraph(doc, f"• {item}")
            elif block["type"] == "ol":
                for index, item in enumerate(block["items"], start=1):
                    WordExporter.add_paragraph(doc, f"{index}. {item}")
            elif block["type"] == "table":
                WordExporter.add_table(doc, block["headers"], block["rows"])
                doc.add_paragraph()

        doc.save(file_path)




# =========================
# THREAD
# =========================

class TestThread(QThread):
    finished = pyqtSignal(bool, str)
    thread_done = pyqtSignal()
    
    def __init__(self, key, url, model_name):
        super().__init__()
        self.key = key
        self.url = url
        self.model_name = model_name
    
    def run(self):
        client = None
        started_at = time.perf_counter()
        try:
            log_event(logging.INFO, "api_test_start", base_url=self.url, model=self.model_name)
            client = create_llm_adapter(self.key, self.url, self.model_name)
            client.chat("你好，测试连接是否正常。")
            log_event(
                logging.INFO,
                "api_test_done",
                base_url=self.url,
                model=self.model_name,
                duration_ms=elapsed_ms(started_at)
            )
            self.finished.emit(True, "API连接成功")
        except Exception as e:
            logger.error(
                build_log_message(
                    "api_test_failed",
                    base_url=self.url,
                    model=self.model_name,
                    duration_ms=elapsed_ms(started_at),
                    error=e
                ),
                exc_info=True
            )
            translated_error = translate_error_message(str(e))
            self.finished.emit(False, translated_error)
        finally:
            if client is not None:
                client.close()
            self.thread_done.emit()

class ResearchThread(QThread):

    finished = pyqtSignal(str)
    error = pyqtSignal(str)
    stream_chunk = pyqtSignal(str)  # 流式输出信号
    search_sources_ready = pyqtSignal(list)
    search_sources_error = pyqtSignal(str)
    status_message = pyqtSignal(str, str)  # (message, detail)
    thread_done = pyqtSignal()

    def __init__(self, api_key, base_url, model_name, prompt, request_id=None, use_search=True, search_query="", output_format="markdown"):
        super().__init__()

        self.api_key = api_key
        self.base_url = base_url
        self.model_name = model_name
        self.prompt = prompt
        self.request_id = request_id or new_request_id("REQ")
        self._is_cancelled = False
        self.use_search = use_search
        self.search_query = search_query
        self.output_format = output_format

    def cancel(self):
        log_event(logging.INFO, "research_cancel_requested", request_id=self.request_id, model=self.model_name)
        self._is_cancelled = True

    def is_cancelled(self):
        return self._is_cancelled

    def run(self):
        started_at = time.perf_counter()
        log_event(
            logging.INFO,
            "research_thread_start",
            request_id=self.request_id,
            model=self.model_name,
            prompt_chars=len(self.prompt or "")
        )
        client = None
        search_provider = None
        try:
            if self.is_cancelled():
                raise CancelledError("research cancelled")
            client = create_llm_adapter(
                self.api_key,
                self.base_url,
                self.model_name
            )
            max_output_tokens = max_output_tokens_for_request(
                self.model_name,
                self.base_url,
                self.output_format
            )
            search_provider = create_search_provider(client, use_search=self.use_search)

            def stream_callback(chunk):
                if self.is_cancelled():
                    raise CancelledError("research cancelled")
                self.stream_chunk.emit(chunk)

            prompt = self.prompt
            search_instruction = build_procurement_search_instruction(self.search_query)
            if self.use_search and search_instruction:
                prompt = f"{search_instruction}\n\n---\n\n{prompt}"
            if self.use_search and search_provider.can_search():
                try:
                    self.status_message.emit(search_provider.status_message, search_provider.status_detail)
                    sources = search_provider.search(
                        self.search_query or self.prompt,
                        count=SEARCH_SOURCE_COUNT,
                        cancel_checker=self.is_cancelled,
                        request_id=self.request_id
                    )
                    if self.is_cancelled():
                        raise CancelledError("research cancelled")
                    self.search_sources_ready.emit(sources)
                    source_block = build_sources_prompt_block(sources)
                    if source_block:
                        prompt = f"{prompt}\n\n---\n\n{source_block}"
                except CancelledError:
                    raise
                except Exception as e:
                    logger.warning(
                        build_log_message(
                            "api_call_exception_retry",
                            request_id=self.request_id,
                            model=self.model_name,
                            source=search_provider.source_name,
                            error=e
                        ),
                        exc_info=True
                    )
                    self.search_sources_error.emit(translate_error_message(str(e)))

            result = client.chat(
                prompt,
                stream=True,
                callback=stream_callback,
                cancel_checker=self.is_cancelled,
                request_id=self.request_id,
                use_search=self.use_search,
                source_callback=self.search_sources_ready.emit,
                max_tokens=max_output_tokens
            )
            if self.is_cancelled():
                raise CancelledError("research cancelled")
            log_event(
                logging.INFO,
                "research_raw_result_ready",
                request_id=self.request_id,
                chars=len(result or ""),
                duration_ms=elapsed_ms(started_at)
            )
            if self.output_format == "html":
                result = strip_html_code_fence(result)
            else:
                result = ReportOptimizer.local_fix(result)
                result = ReportOptimizer.optimize(result)
            if self.is_cancelled():
                raise CancelledError("research cancelled")
            log_event(
                logging.INFO,
                "research_thread_done",
                request_id=self.request_id,
                chars=len(result or ""),
                duration_ms=elapsed_ms(started_at)
            )
            self.finished.emit(result)
        except CancelledError:
            log_event(
                logging.INFO,
                "research_thread_cancelled",
                request_id=self.request_id,
                duration_ms=elapsed_ms(started_at)
            )
            self.error.emit("调研已被取消")
        except Exception as e:
            if isinstance(e, CancelledError) or "research cancelled" in str(e) or "调研已被取消" in str(e):
                log_event(
                    logging.INFO,
                    "research_thread_cancelled",
                    request_id=self.request_id,
                    duration_ms=elapsed_ms(started_at)
                )
                self.error.emit("调研已被取消")
            else:
                logger.error(
                    build_log_message(
                        "research_thread_failed",
                        request_id=self.request_id,
                        model=self.model_name,
                        duration_ms=elapsed_ms(started_at),
                        error=e
                    ),
                    exc_info=True
                )
                translated_error = translate_error_message(str(e))
                self.error.emit(translated_error)
        finally:
            if search_provider is not None:
                search_provider.close()
            if client is not None:
                client.close()
            self.thread_done.emit()


class BackgroundTaskThread(QThread):
    success = pyqtSignal(object)
    error = pyqtSignal(str)
    thread_done = pyqtSignal()

    def __init__(self, task, task_name="后台任务"):
        super().__init__()
        self._task = task
        self._task_name = task_name

    def run(self):
        started_at = time.perf_counter()
        try:
            result = self._task()
            log_event(
                logging.INFO,
                "background_task_done",
                task=self._task_name,
                duration_ms=elapsed_ms(started_at)
            )
            self.success.emit(result)
        except Exception as e:
            logger.error(
                build_log_message(
                    "background_task_failed",
                    task=self._task_name,
                    duration_ms=elapsed_ms(started_at),
                    error=e
                ),
                exc_info=True
            )
            self.error.emit(str(e))
        finally:
            self.thread_done.emit()


class PreviewTextBrowser(QTextBrowser):
    """预览专用浏览器：支持 Ctrl + 鼠标滚轮缩放。"""
    zoom_requested = pyqtSignal(int)

    def wheelEvent(self, event):
        if event.modifiers() & Qt.ControlModifier:
            delta_y = event.angleDelta().y()
            if delta_y:
                steps = int(delta_y / 120) if abs(delta_y) >= 120 else (1 if delta_y > 0 else -1)
                self.zoom_requested.emit(steps)
                event.accept()
                return
        super().wheelEvent(event)


class SourceSplitterHandle(QSplitterHandle):
    """结果页左右分栏把手：可拖拽，也可点击折叠/展开来源。"""

    def __init__(self, orientation, parent):
        super().__init__(orientation, parent)
        self._splitter = parent
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        layout.addStretch()
        self._label = QLabel("◀")
        self._label.setAlignment(Qt.AlignCenter)
        self._label.setFixedSize(10, 64)
        self._label.setStyleSheet(
            "QLabel {"
            "  color: #ffffff;"
            "  background-color: #455a64;"
            "  border: 1px solid #37474f;"
            "  border-radius: 5px;"
            "  font-size: 8pt;"
            "  font-weight: bold;"
            "}"
            "QLabel:hover {"
            "  color: #ffffff;"
            "  background-color: #263238;"
            "  border-color: #1f2a30;"
            "}"
        )
        self._label.setCursor(Qt.PointingHandCursor)
        self._label.mouseReleaseEvent = self._on_arrow_clicked
        layout.addWidget(self._label)
        layout.addStretch()
        self.setCursor(Qt.SplitHCursor if orientation == Qt.Horizontal else Qt.SplitVCursor)
        self.setStyleSheet(f"QFrame {{ background-color: {UI_THEME['splitter_bg']}; }}")

    def set_collapsed(self, collapsed):
        self._label.setText("▶" if collapsed else "◀")
        self._label.setToolTip("展开搜索来源" if collapsed else "收起搜索来源")

    def _on_arrow_clicked(self, event):
        if event.button() == Qt.LeftButton and hasattr(self._splitter, "toggle_sources_panel"):
            self._splitter.toggle_sources_panel()
            event.accept()
            return
        QLabel.mouseReleaseEvent(self._label, event)


class SourceSplitter(QSplitter):
    """带来源折叠按钮的分栏控件。"""

    def __init__(self, orientation, owner):
        super().__init__(orientation)
        self._owner = owner

    def createHandle(self):
        return SourceSplitterHandle(self.orientation(), self)

    def toggle_sources_panel(self):
        self._owner.toggle_search_sources_panel()

    def update_handle_state(self, collapsed):
        handle = self.handle(1)
        if hasattr(handle, "set_collapsed"):
            handle.set_collapsed(collapsed)


# =========================
# MAIN WINDOW
# =========================

class MainWindow(QMainWindow):

    def _build_app_stylesheet(self):
        t = UI_THEME
        return f"""
            QMainWindow {{
                background-color: {t['window_bg']};
            }}
            QTabWidget::pane {{
                border: none;
                background-color: {t['window_bg']};
            }}
            QTabBar::tab {{
                background-color: {t['tab_bar_bg']};
                color: {t['tab_bar_text']};
                padding: 9px 22px;
                margin: 10px 4px 0 0;
                border-radius: 6px;
                font-size: 10pt;
                min-width: 120px;
            }}
            QTabBar::tab:selected {{
                background-color: {t['panel_bg']};
                color: {t['primary_dark']};
                font-weight: bold;
            }}
            QTabBar::tab:hover:!selected {{
                background-color: {t['tab_bar_hover']};
            }}
            QGroupBox {{
                border: 1px solid {t['border']};
                border-radius: 8px;
                margin-top: 14px;
                padding: 14px;
                background-color: {t['panel_bg']};
                font-size: 10pt;
            }}
            QGroupBox::title {{
                subcontrol-origin: margin;
                left: 14px;
                padding: 0 8px;
                font-weight: bold;
                color: {t['primary_dark']};
            }}
            QFrame#side_panel, QFrame#workspace_panel, QFrame#status_panel {{
                background-color: {t['panel_bg']};
                border: 1px solid {t['border']};
                border-radius: 8px;
            }}
            QLabel#section_title {{
                color: {t['text_strong']};
                font-size: 12pt;
                font-weight: bold;
                background: transparent;
            }}
            QLabel#section_caption {{
                color: {t['text_muted']};
                font-size: 9pt;
                background: transparent;
            }}
            QLabel {{
                font-size: 10pt;
                color: {t['text']};
            }}
            QPushButton {{
                background-color: {t['primary']};
                color: white;
                border: 1px solid {t['primary_dark']};
                border-radius: 6px;
                padding: 8px 18px;
                font-size: 10pt;
            }}
            QPushButton:hover {{
                background-color: {t['primary_dark']};
                border-color: {t['primary_dark']};
            }}
            QPushButton:disabled {{
                background-color: {t['btn_disabled_bg']};
                color: {t['btn_disabled_text']};
                border-color: {t['border']};
            }}
            QPushButton#primary_btn {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {t['primary_gradient_start']}, stop:1 {t['primary_gradient_end']});
                color: white;
                border-radius: 8px;
                font-size: 12pt;
                font-weight: bold;
                padding: 12px 26px;
                min-height: 46px;
            }}
            QPushButton#primary_btn:hover {{
                background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 {t['primary_dark']}, stop:1 {t['primary_gradient_hover_end']});
            }}
            QPushButton#cancel_btn {{
                background-color: {t['danger']};
            }}
            QPushButton#cancel_btn:hover {{
                background-color: {t['danger_dark']};
            }}
            QPushButton#cancel_btn:disabled {{
                background-color: {t['cancel_disabled_bg']};
                color: #fff;
            }}
            QPushButton#secondary_btn {{
                background-color: {t['toggle_off_bg']};
                color: {t['toggle_off_text']};
                border: 1px solid {t['toggle_off_border']};
            }}
            QPushButton#secondary_btn:hover {{
                background-color: {t['secondary_btn_hover_bg']};
                border-color: {t['secondary_btn_hover_border']};
            }}
            QPushButton#toolbar_btn {{
                background-color: transparent;
                color: {t['toggle_off_text']};
                border: 1px solid {t['text_browser_border']};
                border-radius: 6px;
                padding: 7px 14px;
            }}
            QPushButton#toolbar_btn:hover {{
                background-color: {t['list_item_hover_bg']};
                border-color: {t['secondary_btn_hover_border']};
                color: {t['primary_dark']};
            }}
            QPushButton#export_btn {{
                background-color: {t['export']};
                color: white;
                border-radius: 6px;
                padding: 8px 18px;
            }}
            QPushButton#export_btn:hover {{
                background-color: {t['export_dark']};
            }}
            QPushButton#toggle_btn {{
                background-color: {t['toggle_off_bg']};
                color: {t['toggle_off_text']};
                border: 1px solid {t['toggle_off_border']};
                padding: 8px 10px;
                min-width: 52px;
            }}
            QPushButton#toggle_btn:hover {{
                background-color: {t['secondary_btn_hover_bg']};
            }}
            QLineEdit, QTextEdit {{
                border: 1px solid {t['border_strong']};
                border-radius: 6px;
                padding: 7px;
                background-color: {t['panel_bg']};
                font-size: 10pt;
                color: {t['text']};
            }}
            QLineEdit:focus, QTextEdit:focus {{
                border: 1px solid {t['primary_bright']};
                background-color: {t['panel_soft']};
            }}
            QLineEdit:disabled {{
                background-color: {t['input_disabled_bg']};
                color: {t['text_muted']};
            }}
            QComboBox {{
                border: 1px solid {t['border_strong']};
                border-radius: 6px;
                padding: 7px;
                background-color: {t['panel_bg']};
                font-size: 10pt;
                color: {t['text']};
            }}
            QComboBox QAbstractItemView {{
                background-color: {t['panel_bg']};
                color: {t['text']};
                selection-background-color: {t['list_item_selected_bg']};
                selection-color: {t['text_strong']};
            }}
            QTextBrowser {{
                border: 1px solid {t['text_browser_border']};
                border-radius: 6px;
                background-color: {t['result_bg']};
                font-size: 10pt;
                padding: 8px;
                color: {t['text']};
            }}
            QListWidget {{
                border: 1px solid {t['text_browser_border']};
                border-radius: 6px;
                background-color: {t['panel_bg']};
                outline: none;
                color: {t['text']};
            }}
            QListWidget::item {{
                padding: 8px 10px;
                border-bottom: 1px solid {t['panel_muted']};
            }}
            QListWidget::item:hover {{
                background-color: {t['list_item_hover_bg']};
            }}
            QListWidget::item:selected {{
                background-color: {t['list_item_selected_bg']};
                color: {t['primary_dark']};
            }}
            QProgressBar {{
                border: 1px solid {t['progress_border']};
                border-radius: 5px;
                background-color: {t['progress_bg']};
                text-align: center;
                font-size: 9pt;
            }}
            QProgressBar::chunk {{
                background-color: {t['progress_chunk']};
                border-radius: 5px;
            }}
            QSplitter::handle {{
                background-color: {t['text_browser_border']};
                width: 4px;
                height: 4px;
            }}
            QSplitter::handle:hover {{
                background-color: {t['primary_bright']};
            }}
            QPushButton#chip_btn {{
                background-color: {t['chip_bg']};
                color: {t['chip_text']};
                border: 1px solid {t['chip_border']};
                border-radius: 12px;
                padding: 3px 10px;
                font-size: 8.5pt;
                min-height: 22px;
            }}
            QPushButton#chip_btn:hover {{
                border-color: {t['primary_bright']};
                color: {t['primary_bright']};
            }}
            QPushButton#chip_btn:checked {{
                background-color: {t['primary_bright']};
                color: white;
                border-color: {t['primary_bright']};
            }}
            QPushButton#chip_btn:checked:hover {{
                background-color: {t['primary_dark']};
                border-color: {t['primary_dark']};
            }}
            QPushButton#type_card {{
                background-color: {t['panel_bg']};
                color: {t['text']};
                border: 1px solid {t['border_strong']};
                border-radius: 8px;
                padding: 10px 16px;
                font-size: 10pt;
                text-align: left;
            }}
            QPushButton#type_card:hover:!checked {{
                border-color: {t['secondary_btn_hover_border']};
                background-color: {t['list_item_hover_bg']};
            }}
            QPushButton#type_card:checked {{
                border-color: {t['primary_bright']};
                background-color: {t['list_item_selected_bg']};
                color: {t['primary_dark']};
                font-weight: bold;
            }}
            QPushButton#chip_ctrl_sel {{
                font-size: 9pt;
                padding: 2px 12px;
                border-radius: 5px;
                background-color: {t['list_item_selected_bg']};
                color: {t['primary_dark']};
                border: 1px solid {t['secondary_btn_hover_border']};
                min-height: 28px;
            }}
            QPushButton#chip_ctrl_sel:hover {{ background-color: {t['list_item_hover_bg']}; }}
            QPushButton#chip_ctrl_clr {{
                font-size: 9pt;
                padding: 2px 12px;
                border-radius: 5px;
                background-color: {t['cancel_disabled_bg']};
                color: {t['danger']};
                border: 1px solid {t['danger']};
                border: 1px solid #f0b6b8;
                min-height: 28px;
            }}
            QPushButton#chip_ctrl_clr:hover {{ background-color: #ffdfe1; }}
            QScrollBar:vertical {{
                background: {t['scrollbar_bg']};
                width: 8px;
            }}
            QScrollBar::handle:vertical {{
                background: {t['border_strong']};
                border-radius: 4px;
                min-height: 20px;
            }}
            QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {{
                height: 0px;
            }}
        """

    def _preload_theme(self):
        """在 UI 构建前从配置文件恢复主题，避免先用浅色构建再切换。"""
        try:
            config_path = self._resolve_config_file_for_read()
            if config_path:
                with open(config_path, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)
                saved_theme = str(cfg.get("theme") or "").strip()
                if saved_theme in ("light", "dark"):
                    self._theme_name = saved_theme
                    UI_THEME.clear()
                    UI_THEME.update(DARK_THEME if saved_theme == "dark" else LIGHT_THEME)
        except Exception:
            pass

    def toggle_theme(self):
        """在浅色/深色主题之间切换。"""
        self._theme_name = "dark" if self._theme_name == "light" else "light"
        UI_THEME.clear()
        UI_THEME.update(DARK_THEME if self._theme_name == "dark" else LIGHT_THEME)
        self._apply_theme_to_ui()
        if self._config_loaded:
            self.save_config()

    @staticmethod
    def _apply_palette():
        """将 QApplication 全局调色板同步到当前主题，解决 setAutoFillBackground(True) 控件的背景问题。"""
        t = UI_THEME
        app = QApplication.instance()
        if app is None:
            return
        palette = QPalette()
        palette.setColor(QPalette.Window, QColor(t["window_bg"]))
        palette.setColor(QPalette.WindowText, QColor(t["text"]))
        palette.setColor(QPalette.Base, QColor(t["panel_bg"]))
        palette.setColor(QPalette.AlternateBase, QColor(t["panel_muted"]))
        palette.setColor(QPalette.Text, QColor(t["text"]))
        palette.setColor(QPalette.Button, QColor(t["panel_bg"]))
        palette.setColor(QPalette.ButtonText, QColor(t["text"]))
        palette.setColor(QPalette.Highlight, QColor(t["primary"]))
        palette.setColor(QPalette.HighlightedText, QColor("#ffffff"))
        app.setPalette(palette)

    def _apply_theme_to_ui(self):
        """递归刷新所有可感知主题切换的 UI 元素。"""
        t = UI_THEME
        self._apply_palette()
        self.setStyleSheet(self._build_app_stylesheet())

        # 切换按钮图标
        self._theme_toggle_btn.setText("☀" if self._theme_name == "dark" else "🌙")
        self._theme_toggle_btn.setStyleSheet(
            "QPushButton {"
            f"  background-color: {t['toggle_off_bg']};"
            f"  color: {t['text']};"
            f"  border: 1px solid {t['border_strong']};"
            "  border-radius: 8px;"
            "  font-size: 16px;"
            "  padding: 0;"
            "}"
            "QPushButton:hover {"
            f"  background-color: {t['primary']};"
            f"  border-color: {t['primary_bright']};"
            "  color: white;"
            "}"
        )

        # ── 扫描并刷新所有标签页 ──
        tabs = getattr(self, "tabs", None)
        if tabs is not None:
            for i in range(tabs.count()):
                page = tabs.widget(i)
                if page is None:
                    continue
                oname = page.objectName()
                if oname:
                    page.setStyleSheet(f"QWidget#{oname} {{ background-color: {t['window_bg']}; }}")
                else:
                    page.setAutoFillBackground(True)
                    pal = page.palette()
                    pal.setColor(QPalette.Window, QColor(t['window_bg']))
                    page.setPalette(pal)
                # 递归刷新子控件中的 QTextBrowser / QProgressBar / QLabel 内联样式
                self._refresh_children_styles(page)

        # 刷新搜索来源面板 HTML
        if hasattr(self, "source_edit") and self.source_edit is not None:
            src = self.result_search_sources if self._search_sources_state not in ("idle", "error") and self.result_search_sources else []
            self.source_edit.setHtml(build_sources_html(src if src else []))

        # 刷新结果预览区
        if hasattr(self, "result_edit") and hasattr(self, "result_text") and self.result_text:
            self._refresh_preview_display()

        # 刷新底部旧状态栏
        self._hide_legacy_status_bar()

        # 刷新顶部状态横幅颜色以匹配新主题
        self._restore_persistent_global_status()

    def _refresh_children_styles(self, parent):
        """遍历控件树，更新依赖主题的内联样式（支持浅→深→浅双向替换）。"""
        t = UI_THEME

        # ── 构建完整双向颜色映射：所有 LIGHT/DARK 已知值 → 当前主题值 ──
        _ALL_THEME_DICTS = (LIGHT_THEME, DARK_THEME)
        _THEME_KEYS = (
            "window_bg", "panel_bg", "panel_soft", "panel_muted",
            "border", "border_strong", "text", "text_strong", "text_muted",
            "primary", "primary_dark", "primary_bright", "accent",
            "export", "export_dark", "danger", "danger_dark",
            "source_border", "source_title", "source_link", "source_meta",
            "source_content", "source_heading", "source_muted",
            "status_idle", "scrollbar_bg", "result_bg",
            "input_disabled_bg", "chip_bg", "chip_border", "chip_text",
            "toggle_off_bg", "toggle_off_border", "toggle_off_text",
            "cancel_disabled_bg", "shadow",
            "tab_bar_bg", "tab_bar_text", "tab_bar_hover",
            "btn_disabled_bg", "btn_disabled_text",
            "secondary_btn_hover_bg", "secondary_btn_hover_border",
            "list_item_hover_bg", "list_item_selected_bg",
            "progress_chunk", "progress_bg", "progress_border",
            "text_browser_border", "splitter_bg", "splitter_hover",
            "primary_gradient_start", "primary_gradient_end", "primary_gradient_hover_end",
            "preview_bg", "preview_page_bg", "preview_page_border",
            "preview_text", "preview_heading", "preview_heading_sub",
            "preview_th_bg", "preview_th_border", "preview_td_border",
            "preview_code_bg", "preview_blockquote_border",
            "preview_blockquote_text", "preview_blockquote_bg",
            "status_info", "status_warning", "status_error", "status_success",
        )
        color_map = {}
        for key in _THEME_KEYS:
            for theme_dict in _ALL_THEME_DICTS:
                old_val = theme_dict.get(key, "")
                if old_val and old_val != t.get(key, ""):
                    color_map[old_val] = t.get(key, old_val)

        for child in parent.findChildren(QWidget):
            cname = child.__class__.__name__
            oname = child.objectName() or ""
            try:
                # ── QProgressBar：完全重建内联样式 ──
                if cname == "QProgressBar":
                    child.setStyleSheet(
                        "QProgressBar {"
                        f"  border: 1px solid {t['progress_border']};"
                        f"  background-color: {t['progress_bg']};"
                        "  border-radius: 4px;"
                        "  text-align: center;"
                        "}"
                        "QProgressBar::chunk {"
                        f"  background-color: {t['progress_chunk']};"
                        "  border-radius: 3px;"
                        "}"
                    )
                    continue

                # ── QTextBrowser（非特殊命名控件）：完全重建内联样式 ──
                if cname == "QTextBrowser" and oname not in ("source_edit", "result_edit"):
                    child.setStyleSheet(
                        f"QTextBrowser {{ border:1px solid {t['preview_page_border']};"
                        f" border-radius:6px; background-color:{t['preview_bg']};"
                        f" color:{t['text']}; }}"
                    )
                    continue

                # ── 其他控件：用颜色映射表替换内联样式中的已知颜色值 ──
                ss = child.styleSheet()
                if not ss or not color_map:
                    continue
                new_ss = ss
                changed = False
                for old_color, new_color in color_map.items():
                    if old_color in new_ss:
                        new_ss = new_ss.replace(old_color, new_color)
                        changed = True
                if changed:
                    child.setStyleSheet(new_ss)
            except RuntimeError:
                pass  # 控件可能已被销毁

    def _refresh_preview_display(self):
        """用当前主题重新渲染预览区报告。"""
        if not hasattr(self, "result_edit") or not self.result_text:
            return
        scale = self._preview_scale_from_percent(getattr(self, "_zoom_percent", 100))
        if getattr(self, "result_content_format", "markdown") == "html":
            html = self._build_template_preview_html(self.result_text, scale=scale)
        else:
            html = self._build_preview_html(
                self.result_text,
                scale=scale,
                body_html=None
            )
        self.result_edit.setHtml(html)

    def __init__(self):
        super().__init__()

        self.setWindowTitle("AI市场调研软件  v5.0")
        self.resize(1200, 850)
        # 启动时自动居中显示，兼容不同分辨率屏幕
        _screen = QApplication.primaryScreen().availableGeometry()
        self.move(
            _screen.x() + (_screen.width()  - 1200) // 2,
            _screen.y() + (_screen.height() - 850)  // 2
        )

        self.setMinimumSize(900, 650)   # 防止拖小窗口时布局坍塌

        # 生成程序图标：蓝底白字"调研"，无需外部图片文件
        _icon_px = QPixmap(64, 64)
        _icon_px.fill(QColor(0x19, 0x76, 0xD2))
        _painter = QPainter(_icon_px)
        _painter.setPen(QColor(0xFF, 0xFF, 0xFF))
        _icon_font = QFont("Microsoft YaHei", 18, QFont.Bold)
        _painter.setFont(_icon_font)
        _painter.drawText(_icon_px.rect(), Qt.AlignCenter, "调研")
        _painter.end()
        self.setWindowIcon(QIcon(_icon_px))

        # 设置字体
        font = QFont("Microsoft YaHei", 10)
        QApplication.setFont(font)

        self.result_text = ""
        self.result_content_format = "markdown"
        self.result_render_pipeline = "default_markdown"
        self.result_template_path = ""
        self.result_template_html = ""
        self.result_search_sources = []
        self._search_sources_state = "idle"
        self.history_records = []
        self._history_cache = {}
        self.custom_models = []
        self.model_profiles = {}
        self._active_model_profile_id = None
        self.thread = None
        self.test_thread = None
        self._optimize_thread = None
        self._export_thread = None
        self._history_load_thread = None
        self._history_detail_thread = None
        self._history_edit_thread = None
        self._history_delete_thread = None
        self._history_write_thread = None
        self._pending_history_writes = []
        self._history_reload_requested = False
        self._history_reload_feedback = False
        self._history_requested_detail_id = None
        self._active_request_id = None
        self._research_started_at = None
        self._suspend_model_change_autofill = False
        self._custom_word_count_value = "3000-5000"
        self._theme_name = "light"
        self.app_dir = os.path.dirname(__file__)
        self.config_dir = os.path.join(self.app_dir, 'config')
        self.config_file = os.path.join(self.config_dir, 'config.json')
        self.legacy_config_file = os.path.join(self.app_dir, 'config.json')
        self.template_manager = TemplateManager(self.config_dir)
        self._selected_structure_template_id = self.template_manager.default_template_id("物资类采购")
        self._selected_structure_template_snapshot = ""
        self._active_structure_template = None
        self._active_research_settings = None
        self._config_loaded = False  # 防止 init 阶段误触发保存

        self._preload_theme()
        # 在预加载主题后应用样式和调色板，确保启动时显示正确的主题
        self.setStyleSheet(self._build_app_stylesheet())
        self._apply_palette()
        self.init_ui()
        self.load_config()
        self._start_history_reload(show_feedback=False)

    def _get_model_info(self, index=None):
        combo = getattr(self, "model_combo", None)
        if combo is None or combo.count() == 0:
            return {}
        if index is None:
            index = combo.currentIndex()
        if index < 0 or index >= combo.count():
            return {}
        data = combo.itemData(index)
        if isinstance(data, dict):
            return data
        info = {}
        if isinstance(data, str):
            info["model_name"] = data
        opts = getattr(self, "model_options", [])
        if index < len(opts):
            opt = opts[index]
            if isinstance(opt, dict):
                info.setdefault("model_name", opt.get("model_name"))
                info.setdefault("base_url", opt.get("base_url"))
            elif isinstance(opt, (list, tuple)) and len(opt) >= 2:
                info.setdefault("model_name", opt[0])
                info.setdefault("base_url", opt[1])
        return info

    def _current_model_id(self):
        info = self._get_model_info()
        if info.get("model_name"):
            return info["model_name"]
        if info.get("id"):
            return info["id"]
        combo = getattr(self, "model_combo", None)
        if combo is None:
            return ""
        return combo.currentText().strip()

    def _install_chinese_context_menu(self, *widgets):
        """将 Qt 默认编辑菜单转换为中文显示。"""
        for widget in widgets:
            if widget is None:
                continue
            try:
                widget.setContextMenuPolicy(Qt.CustomContextMenu)
                widget.customContextMenuRequested.connect(
                    lambda pos, _widget=widget: self._show_chinese_context_menu(_widget, pos)
                )
            except Exception as e:
                logger.debug(f"安装中文右键菜单失败: {e}")

    def _show_chinese_context_menu(self, widget, pos):
        try:
            try:
                menu = widget.createStandardContextMenu(pos)
            except TypeError:
                menu = widget.createStandardContextMenu()
            self._translate_context_menu_actions(menu)
            menu.exec_(widget.mapToGlobal(pos))
            menu.deleteLater()
        except Exception as e:
            logger.debug(f"显示中文右键菜单失败: {e}")

    def _translate_context_menu_actions(self, menu):
        translations = {
            "undo": "撤销",
            "redo": "重做",
            "cut": "剪切",
            "copy": "复制",
            "paste": "粘贴",
            "delete": "删除",
            "select all": "全选",
            "copy link location": "复制链接地址",
            "copy link address": "复制链接地址",
            "open link": "打开链接",
            "copy image": "复制图片",
            "save image": "保存图片",
        }
        for action in menu.actions():
            if action.isSeparator():
                continue
            raw_text = action.text() or ""
            key = raw_text.replace("&", "").split("\t")[0].strip().lower()
            key = re.sub(r"\s+", " ", key)
            if key in translations:
                action.setText(translations[key])

    def _build_search_query(self, target, spec_model="", custom=""):
        """为独立搜索接口构建采购场景查询词。"""
        parts = [target, spec_model, custom]
        subject = " ".join(clean_search_source_text(part, 36) for part in parts if clean_search_source_text(part))
        query = f"{subject or target} {PROCUREMENT_SEARCH_KEYWORDS} -百度 -baidu -百度百科 -百科 -科普"
        return clean_search_source_text(query, 160)

    def _find_model_index_by_id(self, model_id):
        combo = getattr(self, "model_combo", None)
        if combo is None or not model_id:
            return -1
        for i in range(combo.count()):
            data = combo.itemData(i)
            if isinstance(data, dict):
                if data.get("model_name") == model_id or data.get("id") == model_id:
                    return i
            elif data == model_id:
                return i
        return -1

    def _normalize_custom_model(self, cm):
        """兼容旧配置，统一自定义模型字段。"""
        if not isinstance(cm, dict):
            return None
        model_id = str(cm.get("model_id") or cm.get("model_name") or cm.get("id") or "").strip()
        base_url = str(cm.get("base_url") or "").strip()
        if not model_id or not base_url:
            return None
        return {"model_id": model_id, "base_url": base_url}

    def _known_model_ids(self):
        ids = {
            str(opt.get("model_name") or "").strip()
            for opt in getattr(self, "model_options", [])
            if isinstance(opt, dict) and str(opt.get("model_name") or "").strip()
        }
        ids.update(
            str(cm.get("model_id") or "").strip()
            for cm in getattr(self, "custom_models", [])
            if isinstance(cm, dict) and str(cm.get("model_id") or "").strip()
        )
        return ids

    def _default_base_url_for_model(self, model_id):
        idx = self._find_model_index_by_id(model_id)
        info = self._get_model_info(idx) if idx >= 0 else {}
        return str(info.get("base_url") or "").strip()

    def _normalize_model_profiles(self, raw_profiles):
        if not isinstance(raw_profiles, dict):
            return {}
        profiles = {}
        for model_id, profile in raw_profiles.items():
            model_id = str(model_id or "").strip()
            if not model_id or not isinstance(profile, dict):
                continue
            normalized = {
                "base_url": str(profile.get("base_url") or "").strip(),
                "remember_api_key": bool(profile.get("remember_api_key", False)),
            }
            api_key = str(profile.get("api_key") or "")
            if normalized["remember_api_key"] and api_key:
                normalized["api_key"] = api_key
            profiles[model_id] = normalized
        return profiles

    def _store_model_profile(self, model_id=None):
        model_id = (model_id or self._current_model_id()).strip()
        if not model_id or not hasattr(self, "base_url_edit") or not hasattr(self, "api_key_edit"):
            return
        remember = bool(
            getattr(self, "remember_api_key_check", None)
            and self.remember_api_key_check.isChecked()
        )
        profile = {
            "base_url": self.base_url_edit.text().strip(),
            "remember_api_key": remember,
        }
        api_key = self.api_key_edit.text()
        if remember and api_key:
            profile["api_key"] = api_key
        self.model_profiles[model_id] = profile

    def _apply_model_profile(self, model_id, *, highlight_base_url=False):
        model_id = (model_id or "").strip()
        if not model_id:
            return
        profile = dict(self.model_profiles.get(model_id) or {})
        base_url = (profile.get("base_url") or self._default_base_url_for_model(model_id)).strip()
        remember = bool(profile.get("remember_api_key", False))
        api_key = profile.get("api_key", "") if remember else ""

        if hasattr(self, "base_url_edit"):
            self.base_url_edit.setText(base_url)
            if highlight_base_url:
                self.base_url_edit.setStyleSheet(
                    "QLineEdit { border: 2px solid #1976D2; background-color: #e3f2fd; }"
                )
                QTimer.singleShot(1200, lambda: self.base_url_edit.setStyleSheet(""))

        if hasattr(self, "api_key_edit"):
            self.api_key_edit.setText(api_key)

        if hasattr(self, "remember_api_key_check"):
            self.remember_api_key_check.blockSignals(True)
            self.remember_api_key_check.setChecked(remember)
            self.remember_api_key_check.blockSignals(False)

        self._active_model_profile_id = model_id

    def _config_payload(self):
        known_model_ids = self._known_model_ids()
        profiles = {
            model_id: profile
            for model_id, profile in self.model_profiles.items()
            if model_id in known_model_ids and isinstance(profile, dict)
        }
        return {
            "model_name": self._current_model_id(),
            "custom_models": self.custom_models,
            "model_profiles": profiles,
            "theme": getattr(self, "_theme_name", "light"),
        }

    def on_model_changed(self, index):
        """当模型下拉框变化时，保存当前模型配置并加载目标模型配置。"""
        if getattr(self, "_suspend_model_change_autofill", False):
            return
        previous_model_id = getattr(self, "_active_model_profile_id", None)
        if previous_model_id:
            self._store_model_profile(previous_model_id)
        self._apply_model_profile(self._current_model_id(), highlight_base_url=True)

    def closeEvent(self, event):
        """窗口关闭时安全退出线程并保存配置。"""
        self._cleanup_thread()
        self._cleanup_optimize_thread()
        self._cleanup_test_thread()
        self._cleanup_export_thread()
        self._cleanup_history_load_thread()
        self._cleanup_history_detail_thread()
        self._cleanup_history_edit_thread()
        self._cleanup_history_delete_thread()
        self._cleanup_history_write_thread()
        if self._has_running_threads():
            logger.info("仍有后台线程在退出中，延迟关闭窗口")
            event.ignore()
            QTimer.singleShot(250, self.close)
            return
        self._flush_pending_history_writes()
        self.save_config()
        super().closeEvent(event)

    def _apply_global_status_visuals(self, message, *, tone="idle", detail=""):
        """将状态样式应用到顶部横幅（跟随当前主题）。"""
        if not hasattr(self, "_global_status_bar"):
            return
        dark = self._theme_name == "dark"
        tone_palettes = {
            "idle": {
                "light": {"bg": "#eef3f8", "border": "#d7e1ea", "text": "#546e7a", "accent": "#90a4ae"},
                "dark":  {"bg": "#22252b", "border": "#363940", "text": "#808691", "accent": "#808691"},
            },
            "info": {
                "light": {"bg": "#e8f3ff", "border": "#a8cdf0", "text": "#064f9e", "accent": "#0f72d9"},
                "dark":  {"bg": "#192436", "border": "#1a3a5c", "text": "#66b3ff", "accent": "#4da6ff"},
            },
            "success": {
                "light": {"bg": "#e8f5e9", "border": "#c8e6c9", "text": "#2e7d32", "accent": "#43a047"},
                "dark":  {"bg": "#192a1e", "border": "#1a3c22", "text": "#4caf50", "accent": "#43a047"},
            },
            "warning": {
                "light": {"bg": "#fff3e0", "border": "#ffe0b2", "text": "#e65100", "accent": "#fb8c00"},
                "dark":  {"bg": "#2a2210", "border": "#3c3018", "text": "#ff9800", "accent": "#fb8c00"},
            },
            "error": {
                "light": {"bg": "#ffebee", "border": "#ffcdd2", "text": "#c62828", "accent": "#e53935"},
                "dark":  {"bg": "#29181a", "border": "#3c2022", "text": "#e5484d", "accent": "#e53935"},
            },
        }
        theme = (tone_palettes.get(tone) or tone_palettes["idle"])
        theme = theme["dark" if dark else "light"]
        self._global_status_bar.setStyleSheet(
            "QFrame {"
            f" background-color: {theme['bg']};"
            f" border-top: 1px solid {theme['border']};"
            f" border-bottom: 1px solid {theme['border']};"
            "}"
        )
        self._global_status_dot.setStyleSheet(
            f"color: {theme['accent']}; font-size: 14pt; font-weight: bold; background: transparent;"
        )
        self._global_status_text.setStyleSheet(
            f"color: {theme['text']}; font-size: 10.5pt; font-weight: bold; background: transparent;"
        )
        self._global_status_detail.setStyleSheet(
            f"color: {theme['text']}; font-size: 9pt; background: transparent;"
        )
        self._global_status_text.setText(message)
        self._global_status_detail.setText(detail or "")

    def _restore_persistent_global_status(self):
        """恢复顶部横幅的持续主状态。"""
        state = getattr(self, "_persistent_global_status", None)
        if not state:
            return
        self._apply_global_status_visuals(
            state["message"],
            tone=state["tone"],
            detail=state["detail"]
        )

    def _set_global_status(self, message, *, tone="idle", detail="", persist=True, timeout_ms=None):
        """更新顶部全局状态横幅。"""
        if not hasattr(self, "_global_status_restore_timer"):
            self._global_status_restore_timer = QTimer(self)
            self._global_status_restore_timer.setSingleShot(True)
            self._global_status_restore_timer.timeout.connect(self._restore_persistent_global_status)

        if persist:
            self._persistent_global_status = {
                "message": message,
                "tone": tone,
                "detail": detail or "",
            }
            if self._global_status_restore_timer.isActive():
                self._global_status_restore_timer.stop()

        self._apply_global_status_visuals(message, tone=tone, detail=detail)

        if not persist and timeout_ms:
            self._global_status_restore_timer.start(timeout_ms)

    def _show_soft_notice(self, message, *, level="success", detail="", timeout_ms=3000):
        """用顶部状态横幅展示短时轻提示，避免底部状态栏不明显。"""
        tone_map = {
            "success": "success",
            "info": "info",
            "warning": "warning",
            "error": "error",
        }
        self._set_global_status(
            message,
            tone=tone_map.get(level, "info"),
            detail=detail,
            persist=False,
            timeout_ms=timeout_ms
        )

    def _hide_legacy_status_bar(self):
        """显式隐藏底部旧状态栏，统一只保留顶部横幅提示。"""
        legacy_status_bar = self.statusBar()
        legacy_status_bar.setSizeGripEnabled(False)
        legacy_status_bar.setStyleSheet(
            "QStatusBar {"
            " border: none;"
            " background: transparent;"
            " min-height: 0px;"
            " max-height: 0px;"
            "}"
        )
        legacy_status_bar.hide()

    def _set_result_status(self, text, color, *, global_message=None, global_tone="info", detail=""):
        """同步更新结果页状态与顶部全局状态。"""
        self.status_label.setText(text)
        self.status_label.setStyleSheet(f"color: {color}; font-size: 9pt; font-weight: bold;")
        if global_message:
            self._set_global_status(global_message, tone=global_tone, detail=detail)

    def _set_test_status(self, text, color, *, global_message=None, global_tone="info", detail=""):
        """同步更新 API 测试状态与顶部全局状态。"""
        self.test_status_label.setText(text)
        self.test_status_label.setStyleSheet(f"color: {color}; font-weight: bold;")
        if global_message:
            self._set_global_status(global_message, tone=global_tone, detail=detail)

    def _clear_thread_attr(self, attr_name, thread=None):
        if not isinstance(attr_name, str):
            logger.warning(f"忽略非法线程属性名: {attr_name!r}")
            return
        current = getattr(self, attr_name, None)
        if thread is None or current is thread:
            setattr(self, attr_name, None)

    def _bind_thread_cleanup(self, thread, attr_name):
        if thread is None:
            return
        done_signal = getattr(thread, "thread_done", None)
        if done_signal is None:
            done_signal = thread.finished
        done_signal.connect(lambda *_args, _attr=attr_name, _thread=thread: self._clear_thread_attr(_attr, _thread))

    def _thread_is_running(self, attr_name):
        thread = getattr(self, attr_name, None)
        if thread is None or not isinstance(thread, QThread):
            return False
        try:
            return thread.isRunning()
        except RuntimeError:
            self._clear_thread_attr(attr_name)
            return False

    def _has_running_threads(self):
        return any(
            self._thread_is_running(attr_name)
            for attr_name in (
                "thread",
                "_optimize_thread",
                "test_thread",
                "_export_thread",
                "_history_load_thread",
                "_history_detail_thread",
                "_history_edit_thread",
                "_history_delete_thread",
                "_history_write_thread",
            )
        )

    def _run_background_task(self, attr_name, task, on_success, *, name="后台任务", on_error=None):
        if self._thread_is_running(attr_name):
            logger.info(f"{name}已在进行中，跳过重复启动")
            return False

        existing = getattr(self, attr_name, None)
        if isinstance(existing, QThread):
            try:
                existing.deleteLater()
            except RuntimeError:
                pass

        thread = BackgroundTaskThread(task, task_name=name)
        setattr(self, attr_name, thread)
        self._bind_thread_cleanup(thread, attr_name)
        thread.success.connect(on_success)
        if on_error is not None:
            thread.error.connect(on_error)
        thread.start()
        return True

    def _stop_thread(self, thread, *, allow_cancel=True, name="线程"):
        """通用的线程停止与资源清理方法。"""
        if thread is None or not isinstance(thread, QThread):
            return None

        try:
            running = thread.isRunning()
        except RuntimeError:
            running = False

        if running:
            logger.info(f"{name}正在停止...")
            if allow_cancel and hasattr(thread, "cancel"):
                try:
                    thread.cancel()
                except Exception as cancel_err:
                    logger.warning(f"{name} cancel 调用失败: {cancel_err}")
            else:
                thread.quit()

            wait_slices_ms = (200, 300, 500, 1000, 1500)
            remaining = True
            for wait_ms in wait_slices_ms:
                if thread.wait(wait_ms):
                    remaining = False
                    break
                logger.info(f"{name}仍在退出中，已等待 {wait_ms} ms")

            if remaining:
                logger.warning(f"{name}尚未完全退出，已保留线程引用等待其自然结束")
                try:
                    thread.finished.connect(thread.deleteLater)
                except Exception:
                    pass
                return thread
        else:
            logger.info(f"{name}已停止，释放残留资源")

        try:
            thread.deleteLater()
        except RuntimeError:
            pass

        logger.info(f"{name}资源已清理")
        return None

    def _cleanup_thread(self):
        """安全清理调研线程资源。"""
        if self.thread is None:
            return
        self.thread = self._stop_thread(self.thread, name="调研线程")

    def _cleanup_optimize_thread(self):
        """清理 AI 优化线程。"""
        if self._optimize_thread is None:
            return
        self._optimize_thread = self._stop_thread(self._optimize_thread, name="AI 优化线程")

    def _cleanup_test_thread(self):
        """清理 API 测试线程。"""
        if self.test_thread is None:
            return
        self.test_thread = self._stop_thread(self.test_thread, allow_cancel=False, name="API 测试线程")

    def _cleanup_export_thread(self):
        """清理导出线程。"""
        if self._export_thread is None:
            return
        self._export_thread = self._stop_thread(self._export_thread, allow_cancel=False, name="导出线程")

    def _cleanup_history_load_thread(self):
        """清理历史记录加载线程。"""
        if self._history_load_thread is None:
            return
        self._history_load_thread = self._stop_thread(self._history_load_thread, allow_cancel=False, name="历史记录加载线程")

    def _cleanup_history_detail_thread(self):
        """清理历史详情加载线程。"""
        if self._history_detail_thread is None:
            return
        self._history_detail_thread = self._stop_thread(self._history_detail_thread, allow_cancel=False, name="历史详情加载线程")

    def _cleanup_history_edit_thread(self):
        """清理历史记录编辑加载线程。"""
        if self._history_edit_thread is None:
            return
        self._history_edit_thread = self._stop_thread(self._history_edit_thread, allow_cancel=False, name="历史编辑加载线程")

    def _cleanup_history_delete_thread(self):
        """清理历史记录删除线程。"""
        if self._history_delete_thread is None:
            return
        self._history_delete_thread = self._stop_thread(self._history_delete_thread, allow_cancel=False, name="历史删除线程")

    def _cleanup_history_write_thread(self):
        """清理历史记录写入线程。"""
        if self._history_write_thread is None:
            return
        self._history_write_thread = self._stop_thread(self._history_write_thread, allow_cancel=False, name="历史记录写入线程")

    def _history_disk_tasks_busy(self):
        return (
            self._thread_is_running("_history_write_thread")
            or self._thread_is_running("_history_delete_thread")
            or bool(self._pending_history_writes)
        )

    def _flush_pending_history_writes(self):
        """窗口关闭前兜底刷完仍在队列里的历史写入任务。"""
        while self._pending_history_writes and not self._thread_is_running("_history_write_thread"):
            task_name, task = self._pending_history_writes.pop(0)
            try:
                task()
                logger.info(f"{task_name}已在关闭前同步完成")
            except Exception as e:
                logger.warning(f"{task_name}在关闭前同步执行失败: {e}")

    def _request_history_reload_after_disk_tasks(self, *, show_feedback):
        self._history_reload_requested = True
        self._history_reload_feedback = self._history_reload_feedback or show_feedback
        if hasattr(self, '_history_count_label'):
            self._history_count_label.setText("等待写入完成...")

    def _maybe_run_deferred_history_reload(self):
        if (
            not self._history_reload_requested
            or self._history_disk_tasks_busy()
            or self._thread_is_running("_history_load_thread")
        ):
            return
        show_feedback = self._history_reload_feedback
        self._history_reload_requested = False
        self._history_reload_feedback = False
        self._start_history_reload(show_feedback=show_feedback)

    def _refresh_history_tab_title(self):
        """同步历史记录 Tab 的徽章数字（条数）。"""
        if not hasattr(self, 'tabs'):
            return
        n = len(self.history_records)
        title = f"🕐  历史记录 ({n})" if n > 0 else "🕐  历史记录"
        self.tabs.setTabText(3, title)

    def _on_tab_changed(self, index):
        """Tab 切换时对新页面执行 180ms 淡入动画。
        QScrollArea 类型的页面（调研设置）跳过动画：
        QGraphicsOpacityEffect 作用于含大量子控件的 QScrollArea 时，
        每帧需全量离屏渲染，导致切换明显卡顿，因此不应用效果。
        """
        widget = self.tabs.widget(index)
        if widget is None:
            return
        widget.setGraphicsEffect(None)
        widget.update()
        if widget.objectName() in {"research_tab_page", "result_tab_page"}:
            self.tabs.repaint()
            widget.repaint()
            return
        # 历史记录页包含列表与富文本详情，半透明淡入时容易透出上一页内容，
        # 导致左侧列表空白区出现“调研结果”的残影，这里直接跳过动画。
        if index == 3:
            widget.update()
            return
        # QScrollArea 页面跳过，直接展示，无动画
        from PyQt5.QtWidgets import QScrollArea
        if isinstance(widget, QScrollArea):
            return
        if widget.objectName() == "result_tab_page":
            return
        effect = QGraphicsOpacityEffect(widget)
        widget.setGraphicsEffect(effect)
        self._tab_anim = QPropertyAnimation(effect, b"opacity", self)
        self._tab_anim.setDuration(180)
        self._tab_anim.setStartValue(0.0)
        self._tab_anim.setEndValue(1.0)
        self._tab_anim.start(QPropertyAnimation.DeleteWhenStopped)

    def init_ui(self):

        # ── 顶部全局状态横幅 ───────────────────────────────────
        self._global_status_bar = QFrame()
        self._global_status_bar.setFixedHeight(40)
        global_status_layout = QHBoxLayout(self._global_status_bar)
        global_status_layout.setContentsMargins(18, 0, 18, 0)
        global_status_layout.setSpacing(10)

        self._global_status_dot = QLabel("●")
        self._global_status_dot.setFixedWidth(14)
        self._global_status_text = QLabel()
        self._global_status_detail = QLabel()
        self._global_status_detail.setAlignment(Qt.AlignRight | Qt.AlignVCenter)

        global_status_layout.addWidget(self._global_status_dot)
        global_status_layout.addWidget(self._global_status_text)
        global_status_layout.addStretch()
        global_status_layout.addWidget(self._global_status_detail)
        global_status_layout.addSpacing(8)
        self._theme_toggle_btn = QPushButton("☀" if self._theme_name == "dark" else "🌙")
        self._theme_toggle_btn.setFixedSize(44, 32)
        self._theme_toggle_btn.setCursor(Qt.PointingHandCursor)
        self._theme_toggle_btn.setToolTip("切换深色/浅色主题")
        self._theme_toggle_btn.setStyleSheet(
            "QPushButton {"
            f"  background-color: {UI_THEME['toggle_off_bg']};"
            f"  color: {UI_THEME['text']};"
            f"  border: 1px solid {UI_THEME['border_strong']};"
            "  border-radius: 8px;"
            "  font-size: 16px;"
            "  padding: 0;"
            "}"
            "QPushButton:hover {"
            f"  background-color: {UI_THEME['primary']};"
            f"  border-color: {UI_THEME['primary_bright']};"
            "  color: white;"
            "}"
        )
        self._theme_toggle_btn.clicked.connect(self.toggle_theme)
        global_status_layout.addWidget(self._theme_toggle_btn)

        # ── Tab 区域（存为实例变量，供页面跳转使用）────────────────
        self.tabs = QTabWidget()

        self.tabs.addTab(self.api_tab(),      "⚙  API配置")
        self.tabs.addTab(self.research_tab(), "🔍  调研设置")
        self.tabs.addTab(self.result_tab(),   "📄  调研结果")
        self.tabs.addTab(self.history_tab(),  "🕐  历史记录")

        # Tab 切换淡入动画
        self.tabs.currentChanged.connect(self._on_tab_changed)

        # ── 整合为父容器 ──────────────────────────────────────────
        central = QWidget()
        central_layout = QVBoxLayout(central)
        central_layout.setContentsMargins(0, 0, 0, 0)
        central_layout.setSpacing(0)
        central_layout.addWidget(self._global_status_bar)
        central_layout.addWidget(self.tabs)
        self.setCentralWidget(central)
        self._hide_legacy_status_bar()
        self._set_global_status("系统空闲", tone="idle", detail="可先测试 API，再开始调研")


# =========================
# API TAB
# =========================

    def api_tab(self):
        widget = QWidget()
        widget.setObjectName("api_tab_page")
        layout = QVBoxLayout()
        layout.setContentsMargins(16, 12, 16, 12)
        layout.setSpacing(12)

        # ── 左右两列容器 ──────────────────────────────────────────
        columns = QHBoxLayout()
        columns.setSpacing(12)

        # ═══════════════════════════════
        # 左列：API配置 + 测试状态 + 测试按钮
        # ═══════════════════════════════
        left_col = QVBoxLayout()
        left_col.setSpacing(10)

        # API配置组（弹性高度 3 份，字段间距加大以充分填充空间）
        api_group = QGroupBox("API配置")
        api_group_layout = QVBoxLayout()
        api_group_layout.setSpacing(0)          # 各字段块之间的间距用 addSpacing 精确控制
        api_group_layout.setContentsMargins(10, 10, 10, 10)

        api_group_layout.addStretch(1)          # 顶部弹性：让字段块垂直居中分布
        api_group_layout.addWidget(QLabel("选择模型:"))
        api_group_layout.addSpacing(4)
        self.model_combo = QComboBox()
        self.model_options = [
            {"model_name": "qwen-plus", "base_url": "https://dashscope.aliyuncs.com/compatible-mode/v1"},
            {"model_name": "glm-5.1", "base_url": "https://open.bigmodel.cn/api/paas/v4"},
        ]
        for opt in self.model_options:
            self.model_combo.addItem(opt["model_name"], opt.copy())
        self.model_combo.setCurrentIndex(0)
        self.model_combo.currentIndexChanged.connect(self.on_model_changed)
        self._active_model_profile_id = self._current_model_id()
        api_group_layout.addWidget(self.model_combo)

        api_group_layout.addStretch(1)          # 字段块间弹性间距
        api_group_layout.addWidget(QLabel("Base URL:"))
        api_group_layout.addSpacing(4)
        self.base_url_edit = QLineEdit()
        self.base_url_edit.setText("https://dashscope.aliyuncs.com/compatible-mode/v1")
        self.base_url_edit.setPlaceholderText("API基础URL（通义千问兼容 OpenAI /chat/completions 地址）")
        api_group_layout.addWidget(self.base_url_edit)

        api_group_layout.addStretch(1)          # 字段块间弹性间距
        api_group_layout.addWidget(QLabel("API Key:"))
        api_group_layout.addSpacing(4)
        api_key_row = QHBoxLayout()
        self.api_key_edit = QLineEdit()
        self.api_key_edit.setPlaceholderText("请输入大模型 API Key（前往对应平台官网获取）")
        self.api_key_edit.setEchoMode(QLineEdit.Password)
        api_key_row.addWidget(self.api_key_edit)
        self.toggle_key_btn = QPushButton("👁")
        self.toggle_key_btn.setObjectName("toggle_btn")
        self.toggle_key_btn.setFixedWidth(40)
        self.toggle_key_btn.setToolTip("显示 API Key")
        self.toggle_key_btn.clicked.connect(self.toggle_api_key_visibility)
        api_key_row.addWidget(self.toggle_key_btn)
        api_group_layout.addLayout(api_key_row)
        
        self.remember_api_key_check = QCheckBox("记住 API Key（保存到本地配置）")
        self.remember_api_key_check.setChecked(False)
        self.remember_api_key_check.setToolTip("默认不保存 API Key；勾选后才会写入本地 config/config.json")
        api_group_layout.addSpacing(6)
        api_group_layout.addWidget(self.remember_api_key_check)
        api_group_layout.addStretch(1)          # 底部弹性

        api_group.setLayout(api_group_layout)
        left_col.addWidget(api_group, 3)        # 占左列 3/4 高度

        # 测试状态组（弹性高度 1 份）
        test_group = QGroupBox("测试状态")
        test_layout = QVBoxLayout()
        test_layout.setSpacing(8)
        test_layout.setContentsMargins(10, 10, 10, 10)

        self.test_status_label = QLabel("状态：空闲")
        self.test_status_label.setStyleSheet(f"color: {UI_THEME['status_idle']}; font-weight: bold;")
        test_layout.addWidget(self.test_status_label)

        self.test_progress_bar = QProgressBar()
        self.test_progress_bar.setVisible(False)
        self.test_progress_bar.setMinimumHeight(20)
        self.test_progress_bar.setStyleSheet(
            "QProgressBar {"
            f"  border: 1px solid {UI_THEME['progress_border']};"
            f"  background-color: {UI_THEME['progress_bg']};"
            "  border-radius: 4px;"
            "}"
            "QProgressBar::chunk {"
            f"  background-color: {UI_THEME['progress_chunk']};"
            "  border-radius: 3px;"
            "}"
        )
        test_layout.addWidget(self.test_progress_bar)
        test_layout.addStretch(1)

        # 测试连接按钮（居中，在测试状态组内部底部，与右侧添加/删除按钮保持水平一致）
        self.test_btn = QPushButton("测试连接")
        self.test_btn.setToolTip("测试当前 API Key 和 Base URL 是否可用")
        self.test_btn.setMinimumWidth(110)
        self.test_btn.setMinimumHeight(34)
        self.test_btn.clicked.connect(self.test_api)
        _test_btn_row = QHBoxLayout()
        _test_btn_row.addStretch()
        _test_btn_row.addWidget(self.test_btn)
        _test_btn_row.addStretch()
        test_layout.addLayout(_test_btn_row)

        test_group.setLayout(test_layout)
        left_col.addWidget(test_group, 1)       # 占左列 1/4 高度

        left_widget = QWidget()
        left_widget.setLayout(left_col)
        columns.addWidget(left_widget, 1)

        # ═══════════════════════════════
        # 右列：自定义大模型
        # ═══════════════════════════════
        right_col = QVBoxLayout()
        right_col.setSpacing(10)

        custom_model_group = QGroupBox("自定义大模型")
        custom_model_layout = QVBoxLayout()
        custom_model_layout.setSpacing(8)

        _cm_hint = QLabel("支持任意兼容 OpenAI /chat/completions 接口的模型。\n列表中的模型已添加到「选择模型」下拉框，可直接在左侧切换使用。")
        _cm_hint.setStyleSheet(f"font-size: 8pt; color: {UI_THEME['source_meta']};")
        _cm_hint.setWordWrap(True)
        custom_model_layout.addWidget(_cm_hint)

        # 已添加的自定义模型列表（无高度上限，随右列自然填充）
        self._custom_model_list = QListWidget()
        self._custom_model_list.setToolTip("点击选中后可删除")
        custom_model_layout.addWidget(self._custom_model_list, 1)  # stretch=1 撑满剩余高度

        # 分隔线
        _sep = QLabel()
        _sep.setFixedHeight(1)
        _sep.setStyleSheet("background-color: #e0e8f0;")
        custom_model_layout.addWidget(_sep)

        # 输入表单
        from PyQt5.QtWidgets import QFormLayout
        _cm_form = QFormLayout()
        _cm_form.setLabelAlignment(Qt.AlignRight | Qt.AlignVCenter)
        _cm_form.setSpacing(6)
        self._cm_id_edit = QLineEdit()
        self._cm_id_edit.setPlaceholderText("如：deepseek-chat（必须输入真实的模型版本）")
        self._cm_url_edit = QLineEdit()
        self._cm_url_edit.setPlaceholderText("如：https://api.deepseek.com/v1")
        _cm_form.addRow("模型版本:", self._cm_id_edit)
        _cm_form.addRow("Base URL:", self._cm_url_edit)
        custom_model_layout.addLayout(_cm_form)

        # 操作按钮行（居中显示，自适应宽度）
        _cm_btn_row = QHBoxLayout()
        _cm_btn_row.setSpacing(8)
        _cm_add_btn = QPushButton("添加")
        _cm_add_btn.setToolTip("将上方填写的模型信息添加到下拉选择框")
        _cm_add_btn.setMinimumWidth(110)
        _cm_add_btn.setMinimumHeight(34)
        _cm_add_btn.clicked.connect(self._add_custom_model)
        _cm_del_btn = QPushButton("删除选中")
        _cm_del_btn.setObjectName("cancel_btn")
        _cm_del_btn.setToolTip("删除上方列表中选中的自定义模型")
        _cm_del_btn.setMinimumWidth(110)
        _cm_del_btn.setMinimumHeight(34)
        _cm_del_btn.clicked.connect(self._remove_custom_model)
        _cm_btn_row.addStretch()
        _cm_btn_row.addWidget(_cm_add_btn)
        _cm_btn_row.addWidget(_cm_del_btn)
        _cm_btn_row.addStretch()
        custom_model_layout.addLayout(_cm_btn_row)

        # 操作反馈标签（添加/错误时短暂显示，平时隐藏）
        self._cm_feedback_label = QLabel("")
        self._cm_feedback_label.setStyleSheet("font-size: 8pt;")
        self._cm_feedback_label.setVisible(False)
        custom_model_layout.addWidget(self._cm_feedback_label)

        custom_model_group.setLayout(custom_model_layout)
        right_col.addWidget(custom_model_group, 1)  # 右列整体纵向撑满

        right_widget = QWidget()
        right_widget.setLayout(right_col)
        columns.addWidget(right_widget, 1)

        layout.addLayout(columns, 1)  # 两列区域纵向撑满整个 tab

        # 字段失焦或切换时自动保存配置（init 阶段由 _config_loaded 标志拦截）
        self.api_key_edit.editingFinished.connect(self.save_config)
        self.base_url_edit.editingFinished.connect(self.save_config)
        self.model_combo.currentIndexChanged.connect(self.save_config)
        self.remember_api_key_check.stateChanged.connect(self.save_config)

        self._install_chinese_context_menu(
            self.base_url_edit,
            self.api_key_edit,
            self._cm_id_edit,
            self._cm_url_edit
        )

        widget.setLayout(layout)
        return widget


    def toggle_api_key_visibility(self):
        if self.api_key_edit.echoMode() == QLineEdit.Password:
            self.api_key_edit.setEchoMode(QLineEdit.Normal)
            self.toggle_key_btn.setText("🔒")
            self.toggle_key_btn.setToolTip("隐藏 API Key")
        else:
            self.api_key_edit.setEchoMode(QLineEdit.Password)
            self.toggle_key_btn.setText("👁")
            self.toggle_key_btn.setToolTip("显示 API Key")

    def test_api(self):
        # 检查是否正在测试中
        if self._thread_is_running("test_thread"):
            QMessageBox.warning(
                self,
                "提示",
                "测试正在进行中，请耐心等待..."
            )
            return

        key = self.api_key_edit.text()
        url = self.base_url_edit.text()
        model_name = self._current_model_id()

        if not key or not url or not model_name:
            QMessageBox.warning(
                self,
                "提示",
                "请填写API Key、Base URL 和模型名称"
            )
            return

        log_event(logging.INFO, "api_test_requested", base_url=url, model=model_name)
        
        # 显示进度条
        self.test_progress_bar.setVisible(True)
        self.test_progress_bar.setRange(0, 0)
        self.test_progress_bar.setFormat("正在测试连接...")
        self._set_test_status(
            "状态：测试中...",
            UI_THEME['status_info'],
            global_message="正在测试 API 连接",
            global_tone="info",
            detail="正在校验当前接口地址、模型与 API Key"
        )
        self.test_btn.setEnabled(False)

        # 创建测试线程
        self.test_thread = TestThread(key, url, model_name)
        self._bind_thread_cleanup(self.test_thread, "test_thread")
        self.test_thread.finished.connect(self.on_test_finished)
        self.test_thread.start()
    
    def on_test_finished(self, success, message):
        """API测试完成回调"""
        # 隐藏进度条
        self.test_progress_bar.setVisible(False)
        self.test_btn.setEnabled(True)
        
        if success:
            self._set_test_status(
                "状态：测试成功",
                "#2e7d32",
                global_message="API 连接正常",
                global_tone="success",
                detail="可以开始调研或继续调整参数"
            )
            log_event(logging.INFO, "api_test_result", success=True)
            self._show_soft_notice(message, level="success", timeout_ms=3500)
        else:
            self._set_test_status(
                "状态：测试失败",
                "#c62828",
                global_message="API 测试失败",
                global_tone="error",
                detail="请检查接口地址、模型名称或 API Key"
            )
            log_event(logging.ERROR, "api_test_result", success=False, error=message)
            QMessageBox.critical(
                self,
                "失败",
                message
            )

    # ── API 配置持久化 ────────────────────────────────────────────

    def _resolve_config_file_for_read(self):
        """优先读取 config/config.json，兼容旧版根目录 config.json。"""
        if os.path.exists(self.config_file):
            return self.config_file
        if os.path.exists(self.legacy_config_file):
            return self.legacy_config_file
        return None

    def _write_config_file(self, cfg):
        os.makedirs(self.config_dir, exist_ok=True)
        with open(self.config_file, 'w', encoding='utf-8') as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)

    def load_config(self):
        """从本地配置文件读取并按模型回填 Base URL / API Key。"""
        needs_migration_write = False
        try:
            config_path = self._resolve_config_file_for_read()
            if config_path:
                needs_migration_write = config_path == self.legacy_config_file
                with open(config_path, 'r', encoding='utf-8') as f:
                    cfg = json.load(f)

                # 先恢复自定义模型（会往 combo 里追加条目），再回填选中项。
                saved_custom = cfg.get('custom_models', [])
                if saved_custom:
                    builtin_model_ids = {
                        str(opt.get("model_name") or "").strip()
                        for opt in self.model_options
                        if isinstance(opt, dict)
                    }
                    self.custom_models = [
                        cm for cm in (self._normalize_custom_model(item) for item in saved_custom)
                        if cm and cm["model_id"] not in builtin_model_ids
                    ]
                    self._rebuild_custom_model_combo()

                self.model_profiles = self._normalize_model_profiles(cfg.get("model_profiles", {}))

                model = str(cfg.get('model_name') or '').strip()
                if not model or self._find_model_index_by_id(model) < 0:
                    model = self._current_model_id()

                # 兼容旧版全局配置：迁移到当前模型的专属配置档案。
                legacy_base_url = str(cfg.get('base_url') or '').strip()
                legacy_api_key = str(cfg.get('api_key') or '')
                legacy_remember = bool(cfg.get('remember_api_key', False))
                if legacy_base_url or legacy_api_key or 'remember_api_key' in cfg:
                    profile = dict(self.model_profiles.get(model) or {})
                    if legacy_base_url and not profile.get("base_url"):
                        profile["base_url"] = legacy_base_url
                    if legacy_remember and legacy_api_key:
                        profile["remember_api_key"] = True
                        profile["api_key"] = legacy_api_key
                    else:
                        profile.setdefault("remember_api_key", False)
                    self.model_profiles[model] = profile
                    needs_migration_write = True

                idx = self._find_model_index_by_id(model)
                if idx >= 0:
                    self._suspend_model_change_autofill = True
                    try:
                        self.model_combo.setCurrentIndex(idx)
                    finally:
                        self._suspend_model_change_autofill = False

                self._apply_model_profile(model)
                logger.info("已加载本地 API 配置")
        except Exception as e:
            logger.warning(f"加载 API 配置失败: {e}")
        finally:
            self._config_loaded = True  # 无论成功与否，解除 init 阶段的保存拦截
            if not getattr(self, "_active_model_profile_id", None):
                self._apply_model_profile(self._current_model_id())
            if needs_migration_write:
                self.save_config()

    def save_config(self):
        """按模型保存 Base URL / API Key 配置档案。"""
        if not self._config_loaded:
            return
        try:
            self._store_model_profile()
            self._write_config_file(self._config_payload())
            logger.info("已保存 API 配置")
        except Exception as e:
            logger.warning(f"保存 API 配置失败: {e}")

    # ── 自定义大模型管理 ──────────────────────────────────────────

    def _add_custom_model(self):
        """将输入框中的自定义模型添加到列表和下拉框。"""
        model_id = self._cm_id_edit.text().strip()
        base_url = self._cm_url_edit.text().strip()
        if not model_id or not base_url:
            QMessageBox.warning(self, "提示", "请填写完整的模型版本和 Base URL")
            return
        for cm in self.custom_models:
            if cm['model_id'] == model_id:
                QMessageBox.warning(self, "提示", f"模型版本「{model_id}」已存在，请使用不同的版本号")
                return
        builtin_model_ids = {
            str(opt.get("model_name") or "").strip()
            for opt in self.model_options
            if isinstance(opt, dict)
        }
        if model_id in builtin_model_ids:
            QMessageBox.warning(self, "提示", f"模型版本「{model_id}」已是内置模型，请直接在左侧选择使用")
            return
        entry = {"model_id": model_id, "base_url": base_url}
        self.custom_models.append(entry)
        self.model_profiles.setdefault(
            model_id,
            {"base_url": base_url, "remember_api_key": False}
        )
        self.model_combo.addItem(
            f"[自定义] {model_id}",
            {"model_name": model_id, "base_url": base_url, "source": "custom"}
        )
        self._refresh_custom_model_list()
        # 滚动并高亮刚添加的条目
        new_row = self._custom_model_list.count() - 1
        self._custom_model_list.setCurrentRow(new_row)
        self._custom_model_list.scrollToItem(self._custom_model_list.item(new_row))
        # 清空输入框
        self._cm_id_edit.clear()
        self._cm_url_edit.clear()
        # 反馈提示：绿色成功文字，2.5s 后自动隐藏
        if hasattr(self, '_cm_feedback_label'):
            self._cm_feedback_label.setText(f"「{model_id}」已添加到「选择模型」下拉框，可切换到左侧立即使用")
            self._cm_feedback_label.setStyleSheet("font-size: 8pt; color: #2e7d32;")
            self._cm_feedback_label.setVisible(True)
            QTimer.singleShot(2500, lambda: self._cm_feedback_label.setVisible(False))
        self.save_config()

    def _remove_custom_model(self):
        """删除列表中选中的自定义模型。"""
        row = self._custom_model_list.currentRow()
        if row < 0:
            QMessageBox.warning(self, "提示", "请先在列表中选中要删除的自定义模型")
            return
        entry = self.custom_models[row]
        combo_idx = self._find_model_index_by_id(entry['model_id'])
        if combo_idx >= 0:
            if self.model_combo.currentIndex() == combo_idx:
                self.model_combo.setCurrentIndex(0)
            self.model_combo.removeItem(combo_idx)
        self.custom_models.pop(row)
        self.model_profiles.pop(entry['model_id'], None)
        self._refresh_custom_model_list()
        self.save_config()

    def _refresh_custom_model_list(self):
        """根据 self.custom_models 刷新列表控件显示。"""
        if not hasattr(self, '_custom_model_list'):
            return
        self._custom_model_list.clear()
        for cm in self.custom_models:
            item = QListWidgetItem(f"[已添加]  {cm['model_id']}")
            item.setForeground(QColor(0x2e, 0x7d, 0x32))
            item.setToolTip(
                f"此模型已添加到「选择模型」下拉框，可直接在左侧切换使用\n"
                f"模型版本: {cm['model_id']}\n"
                f"Base URL: {cm['base_url']}\n\n"
                f"点击选中此行，再点击「删除选中」可将其移除"
            )
            self._custom_model_list.addItem(item)

    def _rebuild_custom_model_combo(self):
        """从 self.custom_models 重建 combo 中的自定义条目（load_config 时调用）。"""
        builtin_count = len(self.model_options)
        while self.model_combo.count() > builtin_count:
            self.model_combo.removeItem(self.model_combo.count() - 1)
        for cm in self.custom_models:
            self.model_combo.addItem(
                f"[自定义] {cm['model_id']}",
                {"model_name": cm['model_id'], "base_url": cm['base_url'], "source": "custom"}
            )
        self._refresh_custom_model_list()


# =========================
# RESEARCH TAB
# =========================

    def research_tab(self):
        page = QWidget()
        page.setObjectName("research_tab_page")
        page.setAutoFillBackground(True)
        page.setStyleSheet(f"QWidget#research_tab_page {{ background-color: {UI_THEME['window_bg']}; }}")
        page_layout = QVBoxLayout(page)
        page_layout.setContentsMargins(0, 0, 0, 0)
        page_layout.setSpacing(0)

        # ── 外层滚动容器，防止小屏幕截断表单内容 ─────────────────
        _scroll = QScrollArea()
        _scroll.setWidgetResizable(True)
        _scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        _scroll.setStyleSheet(f"QScrollArea {{ border: none; background-color: {UI_THEME['window_bg']}; }}")
        _scroll.viewport().setAutoFillBackground(True)
        widget = QWidget()
        widget.setObjectName("research_form_page")
        widget.setAutoFillBackground(True)
        widget.setStyleSheet(f"QWidget#research_form_page {{ background-color: {UI_THEME['window_bg']}; }}")
        layout = QVBoxLayout()
        layout.setContentsMargins(16, 12, 16, 12)
        layout.setSpacing(12)
        compact_input_height = 46

        # ── 采购类型选择（卡片式）────────────────────────────────
        type_group = QGroupBox("采购类型")
        type_layout = QHBoxLayout()
        type_layout.setSpacing(12)
        self._procurement_type_group = QButtonGroup(widget)
        self._procurement_type_group.setExclusive(True)
        self._radio_goods = QPushButton("📦  物资类采购\n设备 / 耗材等有形货物")
        self._radio_goods.setObjectName("type_card")
        self._radio_goods.setCheckable(True)
        self._radio_goods.setChecked(True)
        self._radio_service = QPushButton("🛠  服务类采购\n咨询 / 保洁 / 软件开发等服务")
        self._radio_service.setObjectName("type_card")
        self._radio_service.setCheckable(True)
        self._procurement_type_group.addButton(self._radio_goods, 0)
        self._procurement_type_group.addButton(self._radio_service, 1)
        type_layout.addWidget(self._radio_goods)
        type_layout.addWidget(self._radio_service)
        type_group.setLayout(type_layout)
        layout.addWidget(type_group)

        # 调研对象组
        target_group = QGroupBox("采购标的（必填）")
        target_layout = QVBoxLayout()
        self.target_edit = QLineEdit()
        self.target_edit.setPlaceholderText("例如：办公电脑设备、安防监控系统、物业保洁服务等")
        self.target_edit.setFixedHeight(compact_input_height)
        target_layout.addWidget(self.target_edit)
        target_group.setLayout(target_layout)
        layout.addWidget(target_group, 1)

        # ── 规格型号设置 ─────────────────────────────────────────
        spec_group = QGroupBox("规格型号")
        spec_layout = QVBoxLayout()
        self.spec_model_edit = QLineEdit()
        self.spec_model_edit.setPlaceholderText("请输入规格型号，例如：ThinkPad T14 Gen 5 i7/32G/1T，或 5年驻场运维服务、7×24小时响应…")
        self.spec_model_edit.setFixedHeight(compact_input_height)
        spec_layout.addWidget(self.spec_model_edit)
        spec_group.setLayout(spec_layout)
        layout.addWidget(spec_group, 1)

        # ── 补充要求设置 ─────────────────────────────────────────
        custom_group = QGroupBox("补充要求")
        custom_layout = QVBoxLayout()
        self.custom_edit = QTextEdit()
        self.custom_edit.setPlaceholderText("请输入补充要求，例如：采购数量、特殊技术参数、资质要求、售后响应、预算关注点等")
        self.custom_edit.setMinimumHeight(72)
        self.custom_edit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        custom_layout.addWidget(self.custom_edit)
        custom_group.setLayout(custom_layout)
        layout.addWidget(custom_group, 2)

        # 报告结构、深度与长度设置
        template_group = QGroupBox("报告结构与长度")
        template_layout = QHBoxLayout()
        template_layout.setSpacing(14)

        def _setting_col(label_text, control):
            col = QVBoxLayout()
            col.setSpacing(4)
            label = QLabel(label_text)
            label.setStyleSheet(f"font-size: 9pt; color: {UI_THEME['source_muted']};")
            label.setFixedHeight(18)
            control.setFixedHeight(38)
            col.addWidget(label)
            col.addWidget(control)
            return col

        def _icon_setting_col(control):
            col = QVBoxLayout()
            col.setSpacing(4)
            label = QLabel("")
            label.setFixedHeight(18)
            control.setFixedSize(38, 38)
            col.addWidget(label)
            col.addWidget(control, 0, Qt.AlignCenter)
            return col

        # 报告深度选择
        self.template_combo = QComboBox()
        self.template_combo.addItems(["标准", "详细", "用户自定义字数"])
        self.template_combo.setCurrentIndex(0)
        self.template_combo.currentIndexChanged.connect(self.on_template_changed)
        template_layout.addLayout(_setting_col("报告深度", self.template_combo), 1)

        # 目标字数
        self.word_count_spin = QLineEdit()
        self.word_count_spin.setText("3000-5000")
        self.word_count_spin.setPlaceholderText("整数或范围，如 3000 或 3000-5000")
        self.word_count_spin.textChanged.connect(self._remember_custom_word_count)
        self.word_count_spin.textChanged.connect(self._validate_word_count_realtime)
        template_layout.addLayout(_setting_col("目标字数", self.word_count_spin), 1)
        self.on_template_changed(self.template_combo.currentIndex())

        # 调研厂家数量
        self.supplier_count_combo = QComboBox()
        for n in [3, 4, 5, 6, 8, 10]:
            self.supplier_count_combo.addItem(f"{n} 家", n)
        self.supplier_count_combo.setCurrentIndex(0)
        self.supplier_count_combo.setToolTip("设置本次报告至少调研的供应商/厂家数量（最少3家）")
        template_layout.addLayout(_setting_col("调研厂家数量", self.supplier_count_combo), 1)

        # 结构模板选择
        self.structure_template_combo = QComboBox()
        self.structure_template_combo.setToolTip("选择报告章节结构；内置模板保持原有生成逻辑，用户模板按上传文件结构生成")
        self.structure_template_combo.currentIndexChanged.connect(self._on_structure_template_changed)
        template_layout.addLayout(_setting_col("结构模板", self.structure_template_combo), 2)

        # 模板操作
        self.template_manage_btn = QPushButton("⚙")
        self.template_manage_btn.setToolTip("上传、预览、重命名或删除结构模板")
        self.template_manage_btn.setStyleSheet(
            f"""
            QPushButton {{
                font-size: 16pt;
                font-weight: bold;
                padding: 0;
                border: none;
                background-color: transparent;
                color: {UI_THEME['source_muted']};
            }}
            QPushButton:hover {{
                background-color: {UI_THEME['panel_muted']};
                color: {UI_THEME['text_strong']};
            }}
            QPushButton:pressed {{
                background-color: {UI_THEME['border']};
            }}
            """
        )
        self.template_manage_btn.clicked.connect(self.show_template_manage_menu)
        template_layout.addLayout(_icon_setting_col(self.template_manage_btn), 0)
        self._radio_goods.toggled.connect(lambda _: self._update_supplier_count_controls())
        self._radio_service.toggled.connect(lambda _: self._update_supplier_count_controls())
        self._radio_goods.toggled.connect(lambda _: self._refresh_structure_template_combo())
        self._radio_service.toggled.connect(lambda _: self._refresh_structure_template_combo())
        self._update_supplier_count_controls()
        self._refresh_structure_template_combo()
        self._install_chinese_context_menu(
            self.target_edit,
            self.spec_model_edit,
            self.custom_edit,
            self.word_count_spin
        )

        template_group.setLayout(template_layout)
        layout.addWidget(template_group)

        widget.setLayout(layout)
        _scroll.setWidget(widget)
        page_layout.addWidget(_scroll, 1)

        # 开始调研按钮
        btn_layout = QHBoxLayout()
        btn_layout.setContentsMargins(16, 8, 16, 10)
        btn = QPushButton("开始调研")
        btn.setToolTip("根据当前 API 配置和调研设置开始生成报告（快捷键：Ctrl+Enter）")
        btn.setShortcut("Ctrl+Return")
        btn.setMinimumHeight(42)
        btn.setMinimumWidth(160)
        btn.setStyleSheet(
            "QPushButton { font-size: 11pt; padding: 10px 36px; font-weight: bold; }"
            f"QPushButton:hover {{ background-color: {UI_THEME['status_info']}; }}"
        )
        btn.clicked.connect(self.start_research)
        btn_layout.addStretch()
        btn_layout.addWidget(btn)
        btn_layout.addStretch()
        page_layout.addLayout(btn_layout)

        return page

    def start_research(self):
        if self._thread_is_running("thread"):
            QMessageBox.warning(
                self,
                "提示",
                "调研正在进行中，请耐心等待..."
            )
            return

        self._cleanup_thread()

        api_key = self.api_key_edit.text().strip()
        base_url = self.base_url_edit.text().strip()
        model_name = self._current_model_id()

        target = self.target_edit.text().strip()
        spec_model = self.spec_model_edit.text().strip()
        custom = self.custom_edit.toPlainText()

        if not api_key or not base_url or not model_name:
            self._set_result_status(
                "状态：API配置错误",
                "#c62828",
                global_message="API 配置不完整",
                global_tone="error",
                detail="请先填写 API Key、Base URL 和模型名称"
            )
            logger.error("API配置不完整（API Key / Base URL / 模型名称 必填）")
            return

        if not target:
            QMessageBox.warning(
                self,
                "提示",
                "请输入调研对象"
            )
            return

        # 获取报告深度、结构模板、目标字数、厂家数量和采购类型
        template = self.template_combo.currentText()
        word_count = self.word_count_spin.text().strip()
        supplier_count = self.supplier_count_combo.currentData()
        procurement_type = self._current_procurement_type()
        structure_template = self._current_structure_template()
        structure_template_payload = None
        try:
            structure_template_payload = self.template_manager.read_template_payload(structure_template)
        except Exception as e:
            logger.warning(f"读取结构模板失败，已回退到内置默认模板: {e}")
            structure_template = self.template_manager.get_template("", procurement_type)
            structure_template_payload = self.template_manager.read_template_payload(structure_template)
            self._refresh_structure_template_combo(preferred_id=structure_template.get("id"))
            self._show_soft_notice(
                "结构模板不可用",
                level="warning",
                detail="已回退到内置默认模板",
                timeout_ms=4000
            )
        structure_template_content = structure_template_payload.get("prompt_template_content")
        structure_template_snapshot = self.template_manager.template_snapshot(
            structure_template,
            structure_template_payload.get("template_markdown")
        )
        self._selected_structure_template_snapshot = structure_template_snapshot
        self._active_structure_template = dict(structure_template)
        content_format = structure_template_payload.get("content_format", "markdown")
        render_pipeline = structure_template_payload.get("render_pipeline", "default_markdown")

        # ── 目标字数格式校验 ─────────────────────────────────────
        if not validate_word_count_input(word_count):
            QMessageBox.warning(
                self, "目标字数格式错误",
                f"「{word_count}」不是合法的字数设置。\n\n"
                "请填写单个整数（如 3000）或范围（如 3000-5000），\n"
                f"有效区间为 {WORD_COUNT_MIN} ~ {WORD_COUNT_MAX} 字。"
            )
            return

        self._active_research_settings = {
            "target": target,
            "spec_model": spec_model,
            "custom": custom,
            "procurement_type": procurement_type,
            "template_id": structure_template.get("id") or "",
            "template_name": structure_template.get("name") or "",
            "template_source": structure_template.get("source") or "",
            "template_snapshot": structure_template_snapshot,
            "content_format": content_format,
            "render_pipeline": render_pipeline,
            "template_snapshot_html": structure_template_payload.get("template_html") or "",
            "template_path": structure_template_payload.get("template_path") or "",
        }

        # 真正开始新一轮调研前，清理上一轮结果状态，避免失败后误用旧报告或旧历史记录 ID。
        self.result_text = ""
        self.result_content_format = content_format
        self.result_render_pipeline = render_pipeline
        self.result_template_path = structure_template_payload.get("template_path") or ""
        self.result_template_html = structure_template_payload.get("template_html") or ""
        self.result_search_sources = []
        self._search_sources_state = "idle"
        self._last_history_id = None
        self._active_request_id = new_request_id("RES")
        self._research_started_at = time.perf_counter()
        log_event(
            logging.INFO,
            "research_start",
            request_id=self._active_request_id,
            target=target,
            model=model_name,
            template=template,
            word_count=word_count,
            supplier_count=supplier_count,
            procurement_type=procurement_type,
            structure_template_id=structure_template.get("id"),
            structure_template_name=structure_template.get("name")
        )
        prompt = PromptBuilder.build(
            target,
            spec_model,
            custom,
            template,
            word_count,
            supplier_count,
            procurement_type,
            template_content=structure_template_content,
            template_name=structure_template.get("name"),
            output_format=content_format
        )

        # 显示进度条（不定模式滚动动画，setFormat 显示已输出字数）
        self.progress_bar.setVisible(True)
        self.progress_bar.setRange(0, 0)
        self.progress_bar.setFormat("联网搜索中…")

        # 调研期间禁用关键输入控件
        self.target_edit.setEnabled(False)

        # 更新状态
        self._set_result_status(
            "状态：联网搜索中，请等待...",
            UI_THEME['status_info'],
            global_message="正在联网搜索",
            global_tone="info",
            detail="正在获取采购与招投标相关来源"
        )

        self.thread = ResearchThread(
            api_key,
            base_url,
            model_name,
            prompt,
            request_id=self._active_request_id,
            search_query=self._build_search_query(target, spec_model, custom),
            output_format=content_format
        )

        self._bind_thread_cleanup(self.thread, "thread")
        self.thread.finished.connect(self.show_result)
        self.thread.error.connect(self.show_error)
        self.thread.stream_chunk.connect(self.append_stream_chunk)  # 连接流式输出信号
        self.thread.search_sources_ready.connect(self.show_search_sources)
        self.thread.search_sources_error.connect(self.show_search_source_error)
        self.thread.status_message.connect(self._on_research_status_message)

        # 启用取消按钮
        self.cancel_btn.setEnabled(True)

        # 初始化流式状态（清空缓冲、启动光标）
        self._init_stream_state()

        self.thread.start()

        # 直接跳转到调研结果选项卡，无需确认弹窗
        self.tabs.setCurrentIndex(2)


# =========================
# RESULT TAB
# =========================

    def result_tab(self):
        widget = QWidget()
        widget.setObjectName("result_tab_page")
        widget.setAutoFillBackground(True)
        widget.setStyleSheet(f"QWidget#result_tab_page {{ background-color: {UI_THEME['window_bg']}; }}")
        layout = QVBoxLayout()
        layout.setContentsMargins(16, 12, 16, 12)

        # 状态和进度组
        status_group = QGroupBox("调研状态")
        status_layout = QGridLayout()
        status_layout.setContentsMargins(8, 3, 8, 4)
        status_layout.setHorizontalSpacing(12)
        status_layout.setVerticalSpacing(3)
        status_group.setMaximumHeight(82)

        # 进度条只占左列，在右侧取消按钮的位置前截断。
        t = UI_THEME
        self.status_label = QLabel("状态：空闲")
        self.status_label.setStyleSheet(f"color: {t['status_idle']}; font-size: 9pt; font-weight: bold;")
        status_layout.addWidget(self.status_label, 0, 0)

        self.progress_bar = QProgressBar()
        self.progress_bar.setVisible(False)
        self.progress_bar.setMinimumHeight(18)
        self.progress_bar.setMaximumHeight(18)
        self.progress_bar.setStyleSheet(
            "QProgressBar {"
            "  font-size: 8pt;"
            "  text-align: center;"
            f"  border: 1px solid {t['progress_border']};"
            "  border-radius: 4px;"
            f"  background-color: {t['progress_bg']};"
            "}"
            "QProgressBar::chunk {"
            f"  background-color: {t['progress_chunk']};"
            "  border-radius: 3px;"
            "}"
        )
        status_layout.addWidget(self.progress_bar, 1, 0)

        self.cancel_btn = QPushButton("取消调研")
        self.cancel_btn.setObjectName("cancel_btn")
        self.cancel_btn.setToolTip("中止当前正在进行的 AI 调研")
        self.cancel_btn.setFixedHeight(30)
        self.cancel_btn.setStyleSheet(
            f"QPushButton#cancel_btn {{"
            "  padding: 5px 12px;"
            "  font-size: 9pt;"
            f"  background-color: {t['danger']};"
            "}"
            f"QPushButton#cancel_btn:hover {{ background-color: {t['danger_dark']}; }}"
            f"QPushButton#cancel_btn:disabled {{ background-color: {t['cancel_disabled_bg']}; color: #fff; }}"
        )
        self.cancel_btn.clicked.connect(self.cancel_research)
        self.cancel_btn.setEnabled(False)
        status_layout.addWidget(self.cancel_btn, 0, 1, 2, 1, Qt.AlignTop)
        status_layout.setColumnStretch(0, 1)
        status_layout.setColumnStretch(1, 0)

        status_group.setLayout(status_layout)
        layout.addWidget(status_group)

        # 结果区：左侧搜索来源，右侧调研报告
        self.result_splitter = SourceSplitter(Qt.Horizontal, self)
        self.result_splitter.setAutoFillBackground(True)
        self.result_splitter.setChildrenCollapsible(True)
        self.result_splitter.setObjectName("result_splitter")
        self.result_splitter.setHandleWidth(10)
        t = UI_THEME
        self.result_splitter.setStyleSheet(
            f"QSplitter#result_splitter {{ background-color: {t['window_bg']}; }}"
            "QSplitter#result_splitter::handle {"
            f"  background-color: {t['splitter_bg']};"
            "  width: 10px;"
            "}"
        )

        self.source_group = QGroupBox("搜索来源")
        self.source_group.setAutoFillBackground(True)
        source_layout = QVBoxLayout()
        self.source_edit = QTextBrowser()
        self.source_edit.setReadOnly(True)
        self.source_edit.setOpenExternalLinks(True)
        self.source_edit.viewport().setAutoFillBackground(True)
        self.source_edit.setStyleSheet(
            "QTextBrowser {"
            f"  background-color: {t['result_bg']};"
            f"  border: 1px solid {t['progress_border']};"
            "  border-radius: 4px;"
            "  padding: 8px;"
            "}"
        )
        self.source_edit.setMinimumWidth(SEARCH_SOURCE_MIN_WIDTH)
        self.source_edit.setHtml(build_sources_html([]))
        source_layout.addWidget(self.source_edit)
        self.source_group.setLayout(source_layout)

        result_group = QGroupBox("调研报告")
        result_group.setAutoFillBackground(True)
        result_layout = QVBoxLayout()
        self.result_edit = QTextBrowser()
        self.result_edit.setReadOnly(True)
        self.result_edit.setOpenExternalLinks(True)
        self.result_edit.viewport().setAutoFillBackground(True)
        self.result_edit.setMinimumHeight(450)
        self.result_edit.setStyleSheet(
            "QTextBrowser {"
            f"  background-color: {UI_THEME['preview_bg']};"
            f"  border: 1px solid {UI_THEME['progress_border']};"
            "  border-radius: 4px;"
            "  padding: 0;"
            "}"
        )
        result_layout.addWidget(self.result_edit)
        result_group.setLayout(result_layout)

        self.result_splitter.addWidget(self.source_group)
        self.result_splitter.addWidget(result_group)
        self.result_splitter.setStretchFactor(0, 20)
        self.result_splitter.setStretchFactor(1, 80)
        self.result_splitter.setSizes([260, 920])
        self._install_chinese_context_menu(self.source_edit, self.result_edit)
        self._sources_panel_collapsed = False
        self._source_panel_last_size = 260
        self.result_splitter.update_handle_state(False)
        self.result_splitter.splitterMoved.connect(self._on_result_splitter_moved)
        layout.addWidget(self.result_splitter)

        # 按钮行（直接用 HBoxLayout，去掉多余的 QGroupBox 边框）
        btn_layout = QHBoxLayout()
        btn_layout.setContentsMargins(0, 6, 0, 4)

        copy_btn = QPushButton("复制报告")
        copy_btn.setObjectName("secondary_btn")
        copy_btn.setToolTip("将报告全文复制到剪贴板")
        copy_btn.clicked.connect(self.copy_result)

        optimize_btn = QPushButton("优化报告")
        optimize_btn.setObjectName("secondary_btn")
        optimize_btn.setToolTip("对报告进行格式优化处理")
        optimize_btn.clicked.connect(self.optimize_report)

        preview_btn = QPushButton("预览报告")
        preview_btn.setObjectName("secondary_btn")
        preview_btn.setToolTip("以导出样式预览 Word/PDF 展示效果")
        preview_btn.clicked.connect(self.preview_report)

        export_btn = QPushButton("导出 Word")
        export_btn.setToolTip("将报告导出为 .docx Word 文档")
        export_btn.clicked.connect(self.export_word)

        pdf_btn = QPushButton("导出 PDF")
        pdf_btn.setToolTip("将报告按格式导出为 PDF 文档")
        pdf_btn.clicked.connect(self.export_pdf)

        btn_layout.addStretch()
        btn_layout.addWidget(copy_btn)
        btn_layout.addWidget(optimize_btn)
        btn_layout.addWidget(preview_btn)
        btn_layout.addWidget(export_btn)
        btn_layout.addWidget(pdf_btn)
        btn_layout.addStretch()

        layout.addLayout(btn_layout)

        widget.setLayout(layout)
        return widget


# =========================
# RESULT HANDLERS
# =========================

    def toggle_search_sources_panel(self):
        """收起/展开左侧搜索来源面板。"""
        if not hasattr(self, "result_splitter"):
            return
        sizes = self.result_splitter.sizes()
        total = sum(sizes) or max(self.result_splitter.width(), 1)

        if getattr(self, "_sources_panel_collapsed", False):
            preferred = getattr(self, "_source_panel_last_size", 260)
            left_size = max(SEARCH_SOURCE_MIN_WIDTH, min(preferred, max(SEARCH_SOURCE_MIN_WIDTH, int(total * 0.28))))
            right_size = max(total - left_size, 360)
            self.result_splitter.setSizes([left_size, right_size])
            self._sources_panel_collapsed = False
            if hasattr(self.result_splitter, "update_handle_state"):
                self.result_splitter.update_handle_state(False)
        else:
            if sizes and sizes[0] > 0:
                self._source_panel_last_size = sizes[0]
            self.result_splitter.setSizes([0, total])
            self._sources_panel_collapsed = True
            if hasattr(self.result_splitter, "update_handle_state"):
                self.result_splitter.update_handle_state(True)

    def _on_result_splitter_moved(self, _pos, _index):
        """用户拖动时保留来源栏最小宽度，折叠只允许通过箭头触发。"""
        if not hasattr(self, "result_splitter") or getattr(self, "_sources_panel_collapsed", False):
            return
        sizes = self.result_splitter.sizes()
        if len(sizes) < 2:
            return
        total = sum(sizes)
        if total <= 0:
            return
        if sizes[0] < SEARCH_SOURCE_MIN_WIDTH:
            self.result_splitter.blockSignals(True)
            self.result_splitter.setSizes([SEARCH_SOURCE_MIN_WIDTH, max(total - SEARCH_SOURCE_MIN_WIDTH, 360)])
            self.result_splitter.blockSignals(False)
            self._source_panel_last_size = SEARCH_SOURCE_MIN_WIDTH
        else:
            self._source_panel_last_size = sizes[0]

    def _set_generating_from_search_status(self, source_count=None):
        detail = "正在基于联网搜索结果生成报告"
        if source_count is not None:
            detail = f"已获取 {source_count} 条搜索来源"
        self._set_result_status(
            "状态：基于搜索信息生成调研报告中...",
            UI_THEME['status_info'],
            global_message="正在生成调研报告",
            global_tone="info",
            detail=detail
        )

    def show_search_sources(self, sources):
        self.result_search_sources = sources or []
        self._search_sources_state = "ready"
        if hasattr(self, "source_edit"):
            self.source_edit.setHtml(build_sources_html(self.result_search_sources))
        if self._thread_is_running("thread"):
            self._set_generating_from_search_status(len(self.result_search_sources))
            if hasattr(self, "progress_bar"):
                self.progress_bar.setFormat("基于搜索信息生成调研报告中… 已输出 0 字")

    def show_search_source_error(self, err):
        self.result_search_sources = []
        self._search_sources_state = "error"
        if hasattr(self, "source_edit"):
            self.source_edit.setHtml(build_sources_html([], status_message=f"搜索来源获取失败：{err}"))
        if self._thread_is_running("thread"):
            self._set_result_status(
                "状态：搜索来源获取失败，继续生成报告中...",
                "#e65100",
                global_message="继续生成调研报告",
                global_tone="warning",
                detail="未获取到结构化来源，报告将继续生成"
            )

    def _on_research_status_message(self, message, detail):
        if self._thread_is_running("thread"):
            self._set_result_status(
                f"状态：{message}",
                UI_THEME['status_info'],
                global_message=message,
                global_tone="info",
                detail=detail
            )
            self.progress_bar.setFormat(f"{message}…")

    def _render_result_word_preview(self, text):
        """在结果页右侧以接近 Word 页面样式展示报告。"""
        if not text:
            self.result_edit.clear()
            return
        scale = self._result_preview_scale()
        if getattr(self, "result_content_format", "markdown") == "html":
            self.result_edit.setHtml(self._build_template_preview_html(text, scale=scale))
        else:
            self.result_edit.setHtml(self._build_preview_html(text, scale=scale))
        self.result_edit.verticalScrollBar().setValue(0)

    def _normalize_result_for_active_pipeline(self, text):
        if getattr(self, "result_content_format", "markdown") == "html":
            return normalize_template_html_content(text, getattr(self, "result_template_html", ""))
        return text

    def show_result(self, text):
        log_event(
            logging.INFO,
            "research_result_ready",
            request_id=self._active_request_id,
            duration_ms=elapsed_ms(self._research_started_at) if self._research_started_at else None,
            result_chars=len(text or "")
        )
        self._stop_stream_cursor()
        settings = getattr(self, "_active_research_settings", None) or {}
        self.result_content_format = settings.get("content_format") or getattr(self, "result_content_format", "markdown")
        self.result_render_pipeline = settings.get("render_pipeline") or getattr(self, "result_render_pipeline", "default_markdown")
        self.result_template_path = settings.get("template_path") or getattr(self, "result_template_path", "")
        self.result_template_html = settings.get("template_snapshot_html") or getattr(self, "result_template_html", "")
        if self.result_content_format == "html":
            stream_raw = getattr(self, "_stream_raw", "")
            final_raw = text or ""
            if len(stream_raw.strip()) > len(str(final_raw).strip()) + 20:
                logger.warning(
                    "最终结果短于已接收流式缓存，已使用流式缓存作为最终报告: final=%s, stream=%s",
                    len(str(final_raw)),
                    len(stream_raw)
                )
                text = stream_raw
        html_maybe_incomplete = (
            self.result_content_format == "html"
            and html_output_looks_incomplete(text)
        )
        self.result_text = self._normalize_result_for_active_pipeline(text)
        self._render_result_word_preview(self.result_text)
        if (
            not self.result_search_sources
            and hasattr(self, "source_edit")
            and self._search_sources_state != "error"
        ):
            self.source_edit.setHtml(build_sources_html([]))
        self.progress_bar.setVisible(False)
        if html_maybe_incomplete:
            self._set_result_status(
                "状态：调研完成（内容可能被截断）",
                "#e65100",
                global_message="调研报告可能未完整输出",
                global_tone="warning",
                detail="模型/API 已结束响应，但检测到 HTML 结构未闭合；建议缩短模板或提高模型输出上限后重试"
            )
        else:
            self._set_result_status(
                "状态：调研完成 ✓",
                "#2e7d32",
                global_message="调研报告已生成",
                global_tone="success",
                detail="可直接复制、预览、优化或导出"
            )
        # 禁用取消按钮，恢复输入控件
        self.cancel_btn.setEnabled(False)
        self.target_edit.setEnabled(True)

        # 窗口不在前台时：闪烁任务栏按钮 + 系统提示音，提醒用户报告已生成
        if not self.isActiveWindow():
            QApplication.alert(self, 0)   # 0 = 持续闪烁直到窗口被激活
            QApplication.beep()

        # 保存历史记录
        target = settings.get("target") or self.target_edit.text()
        spec_model = settings.get("spec_model", self.spec_model_edit.text().strip())
        custom = settings.get("custom", self.custom_edit.toPlainText())
        procurement_type = settings.get("procurement_type") or self._current_procurement_type()
        structure_template = getattr(self, "_active_structure_template", None) or self._current_structure_template()
        if target:
            self.save_history(
                target,
                spec_model,
                custom,
                self.result_text,
                procurement_type,
                request_id=self._active_request_id,
                search_sources=self.result_search_sources,
                template_id=settings.get("template_id") or structure_template.get("id"),
                template_name=settings.get("template_name") or structure_template.get("name"),
                template_source=settings.get("template_source") or structure_template.get("source"),
                template_snapshot=settings.get("template_snapshot") or getattr(self, "_selected_structure_template_snapshot", ""),
                content_format=self.result_content_format,
                render_pipeline=self.result_render_pipeline,
                template_snapshot_html=settings.get("template_snapshot_html") or "",
                template_path=settings.get("template_path") or ""
            )
        self._research_started_at = None
        self._active_research_settings = None

    def show_error(self, err):
        self._stop_stream_cursor()
        self.progress_bar.setVisible(False)
        self.cancel_btn.setEnabled(False)
        self.target_edit.setEnabled(True)

        # 调研被用户主动取消：若已有流式内容则保留，允许导出/复制
        if "调研已被取消" in err:
            partial = getattr(self, "_stream_raw", "")
            if partial:
                log_event(
                    logging.INFO,
                    "research_cancelled_partial_kept",
                    request_id=self._active_request_id,
                    duration_ms=elapsed_ms(self._research_started_at) if self._research_started_at else None,
                    partial_chars=len(partial)
                )
                if getattr(self, "result_content_format", "markdown") == "html":
                    self.result_text = self._normalize_result_for_active_pipeline(partial)
                else:
                    self.result_text = ReportOptimizer.local_fix(partial)
                    self.result_text = ReportOptimizer.optimize(self.result_text)
                self._render_result_word_preview(self.result_text)
                char_count = len(self.result_text)
                self._set_result_status(
                    f"状态：已取消（保留已生成内容）",
                    "#e65100",
                    global_message="调研已取消，但保留已生成内容",
                    global_tone="warning",
                    detail="当前结果仍可复制、预览或导出，但不会保存到历史记录中；可调整参数后重新开始"
                )
            else:
                log_event(
                    logging.INFO,
                    "research_cancelled_no_partial",
                    request_id=self._active_request_id,
                    duration_ms=elapsed_ms(self._research_started_at) if self._research_started_at else None
                )
                self.result_text = ""
                self._set_result_status(
                    "状态：已取消",
                    "#e65100",
                    global_message="调研已取消",
                    global_tone="warning",
                    detail="未生成可保留内容，可调整参数后重新开始"
                )
            self._research_started_at = None
            self._active_research_settings = None
            return

        # 其他错误：显示错误信息
        log_event(
            logging.ERROR,
            "research_failed",
            request_id=self._active_request_id,
            duration_ms=elapsed_ms(self._research_started_at) if self._research_started_at else None,
            error=err
        )
        self.result_text = ""
        self._set_result_status(
            "状态：调研失败 ✗",
            "#c62828",
            global_message="调研失败",
            global_tone="error",
            detail="请检查网络、接口配置或稍后重试"
        )
        
        # 将英文错误信息转换为中文
        translated_err = translate_error_message(err)
        set_message_html(self.result_edit, translated_err)
        self._research_started_at = None
        self._active_research_settings = None

    def _build_preview_html(self, text, scale=1.0, *, body_html=None):
        """构建报告预览用的 HTML，scale=1.0 表示 100%"""
        if body_html is not None:
            body = body_html
        else:
            if not text:
                return "<html><body><p style='color:#c62828;'>暂无内容</p></body></html>"
            body = render_markdown(text)
        base_font = 12.5 * scale
        tbl_font = 11 * scale
        code_font = max(9 * scale, 8)
        h_lg = base_font * 1.55
        h_md = base_font * 1.35
        h_sm = base_font * 1.18
        pt_per_cm = 72 / 2.54
        page_width_pt = 21.0 * pt_per_cm * scale
        page_min_height_pt = 29.7 * pt_per_cm * scale
        page_padding_top_bottom = 2.54 * pt_per_cm * scale
        page_padding_left_right = 3.18 * pt_per_cm * scale
        workspace_padding_y, workspace_padding_x = self._preview_workspace_padding_px()
        _t = UI_THEME
        body = f"""
        <div style="
            font-family:'Microsoft YaHei','PingFang SC',sans-serif;
            box-sizing:border-box;
            width:{page_width_pt:.2f}pt;
            min-height:{page_min_height_pt:.2f}pt;
            margin:0 auto;
            padding:{page_padding_top_bottom:.2f}pt {page_padding_left_right:.2f}pt;
            background-color:{_t['preview_page_bg']};
            border:1px solid {_t['preview_page_border']};
            box-shadow:0 6px 20px {_t['shadow']};
            color:{_t['preview_text']};
            line-height:1.78;
            font-size:{base_font:.2f}pt;
        ">{body}</div>
        """
        body = replace_heading_tags_for_preview(
            body,
            {
                1: f"color:{_t['preview_heading']}; margin:28px 0 14px 0; font-size:{h_lg:.2f}pt; font-weight:bold;",
                2: f"color:{_t['preview_heading']}; margin:24px 0 12px 0; font-size:{h_md:.2f}pt; font-weight:bold;",
                3: f"color:{_t['preview_heading']}; margin:20px 0 10px 0; font-size:{h_sm:.2f}pt; font-weight:bold;",
                4: f"color:{_t['preview_heading_sub']}; margin:18px 0 8px 0; font-size:{h_sm:.2f}pt; font-weight:bold;",
            }
        )
        body = apply_inline_tag_style(body, "p", "margin:12px 0;")
        body = apply_inline_tag_style(body, "ul", "margin:8px 0 8px 26px;")
        body = apply_inline_tag_style(body, "ol", "margin:8px 0 8px 26px;")
        body = apply_inline_tag_style(
            body,
            "table",
            f"border-collapse:collapse; width:100%; margin:16px 0; font-size:{tbl_font:.2f}pt;"
        )
        body = apply_inline_tag_style(body, "th", f"border:1px solid {_t['preview_th_border']}; padding:8px 10px; background-color:{_t['preview_th_bg']}; font-weight:bold; color:{_t['text_strong']};")
        body = apply_inline_tag_style(body, "td", f"border:1px solid {_t['preview_td_border']}; padding:8px 10px;")
        body = apply_inline_tag_style(
            body,
            "code",
            f"font-family:Consolas,'Courier New',monospace; background-color:{_t['preview_code_bg']}; padding:2px 4px; border-radius:3px; font-size:{code_font:.2f}pt;"
        )
        body = apply_inline_tag_style(
            body,
            "pre",
            "background-color:#1b263b; color:#eceff1; padding:14px; border-radius:6px; overflow:auto;"
        )
        body = apply_inline_tag_style(
            body,
            "blockquote",
            f"border-left:4px solid {_t['preview_blockquote_border']}; margin:16px 0; padding:6px 16px; color:{_t['preview_blockquote_text']}; background-color:{_t['preview_blockquote_bg']};"
        )
        style = f"""
        <style>
            body {{
                margin: 0;
                background-color: {_t['preview_bg']};
            }}
            .preview-workspace {{
                box-sizing: border-box;
                width: 100%;
                padding: {workspace_padding_y}px {workspace_padding_x}px;
            }}
        </style>
        """
        return f"<html><head>{style}</head><body><div class='preview-workspace'>{body}</div></body></html>"

    def _optimize_template_html_for_preview(self, html_content, *, ensure_tables=False):
        html_content = normalize_template_html_content(
            html_content,
            getattr(self, "result_template_html", ""),
            ensure_tables=ensure_tables
        )
        body_match = re.search(r"<body[^>]*>(.*?)</body>", html_content, flags=re.IGNORECASE | re.DOTALL)
        body = body_match.group(1) if body_match else html_content
        body = re.sub(r"<th\b([^>]*)>", r"<td\1>", body, flags=re.IGNORECASE)
        body = re.sub(r"</th>", "</td>", body, flags=re.IGNORECASE)

        def _convert_indent_for_preview(match):
            tag = match.group(1)
            before_style = match.group(2) or ""
            quote = match.group(3)
            style = match.group(4) or ""
            after_style = match.group(5) or ""
            indent_match = re.search(r"text-indent\s*:\s*([\d.]+)\s*(ch|em)", style, flags=re.IGNORECASE)
            if not indent_match:
                return match.group(0)
            value = float(indent_match.group(1))
            unit = indent_match.group(2).lower()
            space_count = int(round(value if unit == "ch" else value / 2))
            new_style = re.sub(r"text-indent\s*:\s*[\d.]+\s*(?:ch|em)\s*;?", "", style, flags=re.IGNORECASE).strip().strip(";")
            indent_span = ""
            if space_count > 0:
                indent_span = f'<span style="white-space: pre;">{"　" * space_count}</span>'
            return f"<{tag}{before_style}style={quote}{new_style}{quote}{after_style}>{indent_span}"

        body = re.sub(
            r"<(p|div)\b([^>]*)style=(['\"])(.*?)\3([^>]*)>",
            _convert_indent_for_preview,
            body,
            flags=re.IGNORECASE | re.DOTALL,
        )

        def _ensure_table_style(match):
            attrs = match.group(1) or ""
            if "width=" not in attrs.lower():
                attrs += ' width="100%"'
            if "cellspacing=" not in attrs.lower():
                attrs += ' cellspacing="0"'
            if "cellpadding=" not in attrs.lower():
                attrs += ' cellpadding="0"'
            if "style=" in attrs.lower():
                attrs = re.sub(
                    r'style=(["\'])(.*?)\1',
                    lambda m: f'style={m.group(1)}{m.group(2).rstrip(";")}; width:100%; border-spacing:0;{m.group(1)}',
                    attrs,
                    count=1,
                    flags=re.IGNORECASE,
                )
            else:
                attrs += ' style="width:100%; border-spacing:0; border-collapse:collapse; margin:12px 0;"'
            return f"<table{attrs}>"

        def _ensure_cell_style(match):
            tag = match.group(1)
            attrs = match.group(2) or ""
            if "style=" in attrs.lower():
                attrs = re.sub(
                    r'style=(["\'])(.*?)\1',
                    lambda m: f'style={m.group(1)}{m.group(2).rstrip(";")}; border:1px solid {UI_THEME["preview_td_border"]}; padding:6px 8px; line-height:1.5;{m.group(1)}',
                    attrs,
                    count=1,
                    flags=re.IGNORECASE,
                )
            else:
                attrs += f' style="border:1px solid {UI_THEME["preview_td_border"]}; padding:6px 8px; line-height:1.5;"'
            return f"<{tag}{attrs}>"

        body = re.sub(r"<table\b([^>]*)>", _ensure_table_style, body, flags=re.IGNORECASE)
        body = re.sub(r"<(td)\b([^>]*)>", _ensure_cell_style, body, flags=re.IGNORECASE)
        return body

    def _build_template_preview_html(self, html_content, scale=1.0, *, ensure_tables=False):
        body = self._optimize_template_html_for_preview(html_content, ensure_tables=ensure_tables)
        base_font = 12.5 * scale
        pt_per_cm = 72 / 2.54
        page_width_pt = 21.0 * pt_per_cm * scale
        page_min_height_pt = 29.7 * pt_per_cm * scale
        page_padding_top_bottom = 2.54 * pt_per_cm * scale
        page_padding_left_right = 3.18 * pt_per_cm * scale
        workspace_padding_y, workspace_padding_x = self._preview_workspace_padding_px()
        _t = UI_THEME
        style = f"""
        <style>
            body {{
                margin: 0;
                background-color: {_t['preview_bg']};
            }}
            .preview-workspace {{
                box-sizing: border-box;
                width: 100%;
                padding: {workspace_padding_y}px {workspace_padding_x}px;
            }}
            .preview-page {{
                font-family: SimSun, 'Microsoft YaHei', sans-serif;
                box-sizing: border-box;
                width: {page_width_pt:.2f}pt;
                min-height: {page_min_height_pt:.2f}pt;
                margin: 0 auto;
                padding: {page_padding_top_bottom:.2f}pt {page_padding_left_right:.2f}pt;
                background-color: {_t['preview_page_bg']};
                border: 1px solid {_t['preview_page_border']};
                box-shadow: 0 6px 20px {_t['shadow']};
                color: {_t['preview_text']};
                line-height: 1.6;
                font-size: {base_font:.2f}pt;
            }}
            table {{ width: 100%; border-spacing: 0; border-collapse: collapse; margin: 12px 0; }}
            td {{ border: 1px solid {_t['preview_td_border']}; padding: 6px 8px; vertical-align: top; }}
            h1, h2, h3, h4, h5, h6 {{ color: {_t['preview_heading']}; }}
            .page-break {{ height: 14px; border-top: 1px dashed {_t['preview_page_border']}; margin: 14px 0; page-break-before: always; }}
        </style>
        """
        return f"<html><head>{style}</head><body><div class='preview-workspace'><div class='preview-page'>{body}</div></div></body></html>"

    def _preview_workspace_padding_px(self):
        """预览工作区四周留白，模拟 Word 灰底画布。"""
        return 40, 30

    def _preview_page_size_pt(self):
        """A4 纸尺寸，单位 pt。"""
        pt_per_cm = 72 / 2.54
        return 21.0 * pt_per_cm, 29.7 * pt_per_cm

    def _preview_scale_from_percent(self, percent):
        """将缩放百分比转为预览比例。"""
        return max(0.5, min(1.8, percent / 100.0))

    def _preview_percent_from_scale(self, scale):
        """将预览比例转为缩放百分比。"""
        return int(round(self._preview_scale_from_percent(scale) * 100))

    def _result_preview_scale(self):
        """结果页 Word 风格预览按右侧面板宽度自适应。"""
        if not hasattr(self, "result_edit"):
            return 0.82
        _, workspace_padding_x = self._preview_workspace_padding_px()
        page_width_pt, _ = self._preview_page_size_pt()
        dpi_x = max(self.result_edit.logicalDpiX(), 96)
        page_width_px = page_width_pt * dpi_x / 72.0
        available_width = max(260, self.result_edit.viewport().width() - workspace_padding_x * 2 - 8)
        return max(0.58, min(1.0, available_width / page_width_px))

    # ── 流式输出：光标呼吸 + 节流渲染 ───────────────────────
    def _stream_renders_as_html(self):
        return getattr(self, "result_content_format", "markdown") == "html"

    def _init_stream_state(self):
        """调研开始时初始化流式缓冲和定时器。"""
        self._stream_raw = ""
        self._stream_pending = []
        self._cursor_on  = True
        self._stream_cursor_inserted = False
        self._stream_cursor_char = "|"
        self.result_edit.clear()
        if self._stream_renders_as_html():
            self.result_edit.setHtml(
                self._build_template_preview_html(
                    '<p style="color:#607d8b;">正在生成调研报告...</p>',
                    scale=self._result_preview_scale()
                )
            )
        if hasattr(self, "source_edit"):
            self._search_sources_state = "loading"
            self.source_edit.setHtml(build_sources_html([], status_message="正在获取搜索来源..."))
        if hasattr(self, "progress_bar"):
            self.progress_bar.setFormat("联网搜索中…")

        # Markdown 流式输出使用文本光标；HTML 流式输出直接节流重渲染。
        if not self._stream_renders_as_html():
            if not hasattr(self, "_cursor_timer"):
                self._cursor_timer = QTimer(self)
                self._cursor_timer.timeout.connect(self._blink_cursor)
            self._cursor_timer.start(500)

        # 渲染节流：Markdown 追加文本，HTML 重渲染预览。
        if not hasattr(self, "_render_timer"):
            self._render_timer = QTimer(self)
            self._render_timer.setSingleShot(True)
            self._render_timer.timeout.connect(self._flush_stream)
        if not self._stream_renders_as_html():
            self._set_stream_cursor_visible(True)

    def _blink_cursor(self):
        if self._stream_renders_as_html():
            return
        self._cursor_on = not self._cursor_on
        self._set_stream_cursor_visible(self._cursor_on)

    def _scroll_result_to_bottom(self):
        scrollbar = self.result_edit.verticalScrollBar()
        scrollbar.setValue(scrollbar.maximum())

    def _set_stream_cursor_visible(self, visible):
        """只更新流式阶段末尾的临时光标，避免整段内容反复重绘。"""
        if self._stream_renders_as_html():
            return
        cursor = self.result_edit.textCursor()
        cursor.movePosition(QTextCursor.End)

        if getattr(self, "_stream_cursor_inserted", False):
            cursor.deletePreviousChar()
            self._stream_cursor_inserted = False

        if visible:
            fmt = QTextCharFormat()
            fmt.setForeground(QColor(0x19, 0x76, 0xD2))
            fmt.setFontWeight(QFont.Bold)
            cursor.insertText(self._stream_cursor_char, fmt)
            self._stream_cursor_inserted = True

        self.result_edit.setTextCursor(cursor)
        self._scroll_result_to_bottom()

    def _flush_stream(self):
        """刷新流式输出：Markdown 增量追加，HTML 节流渲染。"""
        pending = "".join(getattr(self, "_stream_pending", []))
        self._stream_pending = []

        if self._stream_renders_as_html():
            if not pending and not getattr(self, "_stream_raw", ""):
                return
            scrollbar = self.result_edit.verticalScrollBar()
            was_at_bottom = scrollbar.value() >= scrollbar.maximum() - 8
            self.result_edit.setHtml(
                self._build_template_preview_html(
                    normalize_template_html_content(
                        getattr(self, "_stream_raw", ""),
                        getattr(self, "result_template_html", ""),
                        ensure_tables=False
                    ),
                    scale=self._result_preview_scale()
                )
            )
            if was_at_bottom:
                QTimer.singleShot(0, self._scroll_result_to_bottom)
            return

        if not pending:
            self._set_stream_cursor_visible(self._cursor_on)
            return

        cursor = self.result_edit.textCursor()
        cursor.movePosition(QTextCursor.End)
        if getattr(self, "_stream_cursor_inserted", False):
            cursor.deletePreviousChar()
            self._stream_cursor_inserted = False
        cursor.insertText(pending)
        self.result_edit.setTextCursor(cursor)
        self._set_stream_cursor_visible(self._cursor_on)

    def _stop_stream_cursor(self):
        """停止流式定时器，并清理末尾临时光标。"""
        if hasattr(self, "_cursor_timer") and self._cursor_timer.isActive():
            self._cursor_timer.stop()
        if hasattr(self, "_render_timer") and self._render_timer.isActive():
            self._render_timer.stop()
        if hasattr(self, "_stream_pending") and self._stream_pending:
            self._flush_stream()
        if not self._stream_renders_as_html() and getattr(self, "_stream_cursor_inserted", False):
            self._set_stream_cursor_visible(False)

    def append_stream_chunk(self, chunk):
        """缓存流式文本并触发增量刷新。"""
        if getattr(self, "_search_sources_state", "") == "loading":
            self._search_sources_state = "generating"
            self._set_generating_from_search_status()
        self._stream_raw += chunk
        self._stream_pending.append(chunk)
        _n = len(self._stream_raw)
        if getattr(self, "_search_sources_state", "") in ("ready", "generating"):
            prefix = "基于搜索信息生成调研报告中"
        elif getattr(self, "_search_sources_state", "") == "error":
            prefix = "继续生成调研报告中"
        else:
            prefix = "正在生成调研报告中"
        self.progress_bar.setFormat(f"{prefix}… 已输出 {_n} 字")
        self._render_timer.start(120 if self._stream_renders_as_html() else 80)

    def cancel_research(self):
        """取消调研"""
        if self._thread_is_running("thread"):
            self.thread.cancel()
            self._set_result_status(
                "状态：正在取消调研...",
                "#e65100",
                global_message="正在取消调研",
                global_tone="warning",
                detail="当前请求正在安全停止，请稍候"
            )
            self.cancel_btn.setEnabled(False)


    def copy_result(self):
        """复制报告内容到剪贴板"""
        if not self.result_text:
            QMessageBox.warning(self, "提示", "暂无报告内容可复制")
            return
        QApplication.clipboard().setText(self.result_text)
        self._show_soft_notice("报告已复制到剪贴板", level="success")

    def optimize_report(self):
        if not self.result_text:
            QMessageBox.warning(self, "提示", "暂无报告内容可优化")
            return
        if getattr(self, "result_content_format", "markdown") == "html":
            self.result_text = self._normalize_result_for_active_pipeline(self.result_text)
            self._render_result_word_preview(self.result_text)
            self._show_soft_notice("HTML 模板报告已完成格式归一化", level="success")
            return

        # ── 弹出优化方式选择对话框 ─────────────────────────────
        dialog = QDialog(self)
        dialog.setWindowTitle("优化报告")
        dialog.setFixedWidth(420)
        dlg_layout = QVBoxLayout(dialog)
        dlg_layout.setSpacing(10)

        dlg_layout.addWidget(QLabel("请选择优化方式："))

        mode_group = QButtonGroup(dialog)
        radio_local = QRadioButton(
            "本地格式修复（快速，无需 API）\n"
            "  · 清理多余空行（最多保留 2 个连续空行）\n"
            "  · 修复表格分隔行缺失、空单元格补 \"-\"\n"
            "  · 确保文档以一级标题开头"
        )
        radio_ai = QRadioButton(
            "AI 润色补全（需要 API，耗时较长）\n"
            "  · 深度润色语言、修正病句和错别字\n"
            "  · 补全缺失章节内容\n"
            "  · 同步执行所有本地格式修复"
        )
        radio_local.setChecked(True)
        mode_group.addButton(radio_local, 0)
        mode_group.addButton(radio_ai, 1)
        dlg_layout.addWidget(radio_local)
        dlg_layout.addWidget(radio_ai)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("开始优化")
        buttons.button(QDialogButtonBox.Cancel).setText("取消")
        buttons.accepted.connect(dialog.accept)
        buttons.rejected.connect(dialog.reject)
        dlg_layout.addWidget(buttons)

        if dialog.exec_() != QDialog.Accepted:
            return

        if mode_group.checkedId() == 0:
            # ── 本地格式修复 ──────────────────────────────────
            logger.info("本地格式修复报告")
            self.result_text = ReportOptimizer.local_fix(self.result_text)
            self._render_result_word_preview(self.result_text)
            self._show_soft_notice("本地格式修复已完成", level="success")
        else:
            # ── AI 润色补全 ───────────────────────────────────
            if self._thread_is_running("_optimize_thread"):
                QMessageBox.warning(self, "提示", "AI 润色正在进行中，请耐心等待...")
                return
            api_key   = self.api_key_edit.text().strip()
            base_url  = self.base_url_edit.text().strip()
            model_name = self._current_model_id()
            if not api_key or not base_url or not model_name:
                QMessageBox.warning(
                    self, "提示",
                    "请先在「API配置」标签页填写 API Key、Base URL 和模型名称"
                )
                return

            logger.info("AI润色报告")
            prompt = ReportOptimizer.build_ai_optimize_prompt(self.result_text)

            self._set_result_status(
                "状态：正在 AI 润色中，请等待...",
                UI_THEME['status_info'],
                global_message="正在 AI 润色报告",
                global_tone="info",
                detail="将补全内容并同步执行本地格式修复"
            )
            self.progress_bar.setVisible(True)
            self.progress_bar.setRange(0, 0)
            self.progress_bar.setFormat("正在润色… 已输出 0 字")

            self._optimize_thread = ResearchThread(api_key, base_url, model_name, prompt, use_search=False)
            self._bind_thread_cleanup(self._optimize_thread, "_optimize_thread")
            self._optimize_thread.finished.connect(self._on_optimize_done)
            self._optimize_thread.error.connect(self._on_optimize_error)
            self._optimize_thread.stream_chunk.connect(self.append_stream_chunk)
            self._init_stream_state()
            if hasattr(self, "source_edit"):
                self._search_sources_state = "ready" if self.result_search_sources else "idle"
                self.source_edit.setHtml(build_sources_html(self.result_search_sources))
            self._optimize_thread.start()

    def preview_report(self):
        """报告导出前预览"""
        if not self.result_text:
            QMessageBox.warning(self, "提示", "暂无报告内容可预览，请先生成调研结果。")
            return

        dialog = QDialog(self)
        dialog.setWindowTitle("报告预览")
        dialog.resize(1080, 820)
        layout = QVBoxLayout(dialog)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        tip = QLabel("预览按 Word 单页视图展示当前报告，纸张为标准 A4，页边距贴近导出效果。支持拖动缩放条，或使用 Ctrl + 鼠标滚轮缩放。")
        tip.setWordWrap(True)
        tip.setStyleSheet(f"color:{UI_THEME['source_muted']};")
        layout.addWidget(tip)

        preview = PreviewTextBrowser()
        preview.setReadOnly(True)
        preview.setOpenExternalLinks(True)
        preview.setStyleSheet(
            f"QTextBrowser {{ border:1px solid {UI_THEME['preview_page_border']}; border-radius:6px; background-color:{UI_THEME['preview_bg']}; }}"
        )
        self._install_chinese_context_menu(preview)
        default_zoom_percent = 90
        if getattr(self, "result_content_format", "markdown") == "html":
            body_html = normalize_template_html_content(self.result_text, getattr(self, "result_template_html", ""))
            preview.setHtml(self._build_template_preview_html(body_html, scale=self._preview_scale_from_percent(default_zoom_percent)))
        else:
            body_html = render_markdown(self.result_text)
            preview.setHtml(
                self._build_preview_html(
                    "",
                    scale=self._preview_scale_from_percent(default_zoom_percent),
                    body_html=body_html
                )
            )
        layout.addWidget(preview, 1)

        controls = QHBoxLayout()
        controls.setSpacing(10)

        zoom_label = QLabel("缩放：")
        zoom_slider = QSlider(Qt.Horizontal)
        zoom_slider.setMinimum(50)
        zoom_slider.setMaximum(180)
        zoom_slider.setSingleStep(5)
        zoom_slider.setPageStep(10)
        zoom_slider.setValue(default_zoom_percent)
        zoom_slider.setFixedWidth(240)

        zoom_value = QLabel(f"{default_zoom_percent}%")
        zoom_value.setStyleSheet(f"color:{UI_THEME['preview_heading_sub']};font-weight:bold;")

        def _apply_zoom(percent):
            scale = self._preview_scale_from_percent(percent)
            scrollbar = preview.verticalScrollBar()
            scroll_ratio = 0.0
            if scrollbar.maximum() > 0:
                scroll_ratio = scrollbar.value() / scrollbar.maximum()
            if getattr(self, "result_content_format", "markdown") == "html":
                preview.setHtml(self._build_template_preview_html(body_html, scale=scale))
            else:
                preview.setHtml(self._build_preview_html("", scale=scale, body_html=body_html))
            QTimer.singleShot(
                0,
                lambda ratio=scroll_ratio: preview.verticalScrollBar().setValue(
                    int(preview.verticalScrollBar().maximum() * ratio)
                )
            )
            zoom_value.setText(f"{int(round(scale * 100))}%")

        def _set_zoom_percent(percent):
            clamped = max(zoom_slider.minimum(), min(zoom_slider.maximum(), int(round(percent))))
            if clamped != zoom_slider.value():
                zoom_slider.setValue(clamped)
            else:
                _apply_zoom(clamped)

        def _fit_width_percent():
            _, workspace_padding_x = self._preview_workspace_padding_px()
            page_width_pt, _ = self._preview_page_size_pt()
            dpi_x = max(preview.logicalDpiX(), 96)
            page_width_px = page_width_pt * dpi_x / 72.0
            available_width = max(200, preview.viewport().width() - workspace_padding_x * 2 - 8)
            return available_width / page_width_px * 100

        def _single_page_percent():
            workspace_padding_y, workspace_padding_x = self._preview_workspace_padding_px()
            page_width_pt, page_height_pt = self._preview_page_size_pt()
            dpi_x = max(preview.logicalDpiX(), 96)
            dpi_y = max(preview.logicalDpiY(), 96)
            page_width_px = page_width_pt * dpi_x / 72.0
            page_height_px = page_height_pt * dpi_y / 72.0
            available_width = max(200, preview.viewport().width() - workspace_padding_x * 2 - 8)
            available_height = max(200, preview.viewport().height() - workspace_padding_y * 2 - 8)
            return min(available_width / page_width_px, available_height / page_height_px) * 100

        fit_width_btn = QPushButton("适应页宽")
        fit_width_btn.setObjectName("secondary_btn")
        fit_width_btn.clicked.connect(lambda: _set_zoom_percent(_fit_width_percent()))

        zoom_100_btn = QPushButton("100%")
        zoom_100_btn.setObjectName("secondary_btn")
        zoom_100_btn.clicked.connect(lambda: _set_zoom_percent(100))

        single_page_btn = QPushButton("单页")
        single_page_btn.setObjectName("secondary_btn")
        single_page_btn.clicked.connect(lambda: _set_zoom_percent(_single_page_percent()))

        def _step_zoom(step):
            if step == 0:
                return
            _set_zoom_percent(zoom_slider.value() + step * 5)

        zoom_slider.valueChanged.connect(_apply_zoom)
        preview.zoom_requested.connect(_step_zoom)

        controls.addWidget(fit_width_btn)
        controls.addWidget(zoom_100_btn)
        controls.addWidget(single_page_btn)
        controls.addWidget(zoom_label)
        controls.addWidget(zoom_slider)
        controls.addWidget(zoom_value)
        controls.addStretch()

        export_word_btn = QPushButton("导出 Word")
        export_word_btn.clicked.connect(self.export_word)
        controls.addWidget(export_word_btn)

        export_pdf_btn = QPushButton("导出 PDF")
        export_pdf_btn.clicked.connect(self.export_pdf)
        controls.addWidget(export_pdf_btn)

        close_btn = QPushButton("关闭预览")
        close_btn.setObjectName("secondary_btn")
        close_btn.clicked.connect(dialog.accept)
        controls.addWidget(close_btn)

        layout.addLayout(controls)
        dialog.exec_()

    def _on_optimize_done(self, text):
        """AI 润色完成后：先做本地修复，再渲染，并同步更新历史记录。"""
        logger.info("AI润色完成")
        self._stop_stream_cursor()
        self.result_text = ReportOptimizer.local_fix(text)
        self._render_result_word_preview(self.result_text)
        self.progress_bar.setVisible(False)
        self._set_result_status(
            "状态：润色完成 ✓",
            "#2e7d32",
            global_message="报告润色完成",
            global_tone="success",
            detail="可继续预览、复制或导出"
        )
        # 将润色后的内容同步回对应历史记录
        _hid = getattr(self, '_last_history_id', None)
        if _hid:
            self._update_history_result(_hid, self.result_text)
        self._show_soft_notice("AI 润色已完成，报告已更新", level="success", timeout_ms=4000)

    def _on_optimize_error(self, err):
        """AI 润色失败处理。"""
        logger.error(f"AI润色失败: {err}")
        self._stop_stream_cursor()
        self.progress_bar.setVisible(False)
        self._set_result_status(
            "状态：润色失败 ✗",
            "#c62828",
            global_message="报告润色失败",
            global_tone="error",
            detail="请检查 API 配置或稍后再试"
        )
        QMessageBox.critical(self, "润色失败", f"AI 润色出错：\n{err}")

    def _update_history_result(self, record_id, new_result):
        """将优化后的报告内容同步写入对应历史记录（内存 + 磁盘）。"""
        for record in self.history_records:
            if record['id'] == record_id:
                cached_record = self._history_cache.get(record_id)
                if isinstance(cached_record, dict):
                    updated_record = dict(cached_record)
                else:
                    updated_record = {
                        "id": record_id,
                        "timestamp": record.get("timestamp"),
                        "target": record.get("target"),
                        "spec_model": record.get("spec_model", ""),
                        "custom": record.get("custom"),
                        "procurement_type": record.get("procurement_type", "物资类采购"),
                    }

                updated_record["result"] = new_result
                self._history_cache[record_id] = updated_record
                record['_loaded'] = True
                logger.info(f"历史记录已同步更新: {record_id}")
                records_snapshot = [dict(item) for item in self.history_records]
                self._enqueue_history_write(
                    "历史记录更新写入",
                    lambda item=dict(updated_record), records=records_snapshot: self._write_history_snapshot(item, records)
                )
                break

    def export_pdf(self):
        if not self.result_text:
            QMessageBox.warning(self, "错误", "没有报告内容")
            return
        target = self.target_edit.text().strip()
        path = choose_export_file(self, "保存PDF", target, "pdf", "PDF Files (*.pdf)")
        if not path:
            return
        export_func = export_html_to_pdf if getattr(self, "result_content_format", "markdown") == "html" else export_markdown_to_pdf
        self._start_export_task("PDF", self.result_text, path, export_func)

    def export_word(self):
        if not self.result_text:
            QMessageBox.warning(
                self,
                "错误",
                "没有报告"
            )
            return
        target = self.target_edit.text().strip()
        path = choose_export_file(self, "保存Word", target, "docx", "Word Files (*.docx)")

        if path:
            if getattr(self, "result_content_format", "markdown") == "html":
                template_path = getattr(self, "result_template_path", "")
                template_html = getattr(self, "result_template_html", "")
                export_func = lambda content, output_path, _tpl=template_path, _html=template_html: export_html_to_word(content, output_path, _tpl, _html)
            else:
                export_func = export_markdown_to_word
            self._start_export_task("Word", self.result_text, path, export_func)

    def _history_file_path(self, record_id):
        return os.path.join(history_dir, f"history_{record_id}.json")

    def _infer_history_content_format(self, item):
        if str(item.get('content_format') or '').lower() == 'html':
            return 'html'
        if str(item.get('render_pipeline') or '').lower() == 'template_html':
            return 'html'
        if str(item.get('template_source') or '').lower() == 'user':
            return 'html'
        if is_probably_html_content(item.get('result', '')):
            return 'html'
        return 'markdown'

    def _history_metadata_from_item(self, item, loaded=False):
        record_id = str(item.get('id') or '').strip()
        if not record_id:
            return None
        content_format = self._infer_history_content_format(item)
        return {
            'id': record_id,
            'timestamp': str(item.get('timestamp') or ''),
            'target': str(item.get('target') or ''),
            'spec_model': str(item.get('spec_model') or ''),
            'custom': str(item.get('custom') or ''),
            'procurement_type': str(item.get('procurement_type') or '物资类采购'),
            'template_id': str(item.get('template_id') or ''),
            'template_name': str(item.get('template_name') or ''),
            'template_source': str(item.get('template_source') or ''),
            'content_format': content_format,
            'render_pipeline': str(item.get('render_pipeline') or ('template_html' if content_format == 'html' else 'default_markdown')),
            'template_path': str(item.get('template_path') or ''),
            '_file_path': self._history_file_path(record_id),
            '_loaded': loaded
        }

    def _persist_history_index(self, records=None):
        records = self.history_records if records is None else records
        index_records = []
        for record in records:
            record_id = str(record.get('id') or '').strip()
            if not record_id:
                continue
            index_records.append({
                'id': record_id,
                'timestamp': str(record.get('timestamp') or ''),
                'target': str(record.get('target') or ''),
                'spec_model': str(record.get('spec_model') or ''),
                'custom': str(record.get('custom') or ''),
                'procurement_type': str(record.get('procurement_type') or '物资类采购'),
                'template_id': str(record.get('template_id') or ''),
                'template_name': str(record.get('template_name') or ''),
                'template_source': str(record.get('template_source') or ''),
                'content_format': self._infer_history_content_format(record),
                'render_pipeline': str(record.get('render_pipeline') or ('template_html' if self._infer_history_content_format(record) == 'html' else 'default_markdown')),
                'template_path': str(record.get('template_path') or ''),
            })
        with open(history_index_file, 'w', encoding='utf-8') as f:
            json.dump(index_records, f, ensure_ascii=False, indent=2)

    def _rebuild_history_index(self):
        rebuilt_records = []
        for filename in os.listdir(history_dir):
            if not (filename.startswith('history_') and filename.endswith('.json')):
                continue
            file_path = os.path.join(history_dir, filename)
            try:
                with open(file_path, 'r', encoding='utf-8') as f:
                    full_item = json.load(f)
                metadata = self._history_metadata_from_item(full_item, loaded=False)
                if metadata:
                    rebuilt_records.append(metadata)
            except Exception as e:
                logger.error(f"重建历史索引时读取失败: {str(e)}")
        rebuilt_records.sort(key=lambda x: x['timestamp'], reverse=True)
        self._persist_history_index(rebuilt_records)
        logger.info(f"历史索引已重建，共 {len(rebuilt_records)} 条")
        return rebuilt_records

    def _load_history_metadata_index(self):
        with open(history_index_file, 'r', encoding='utf-8') as f:
            raw_records = json.load(f)
        if not isinstance(raw_records, list):
            raise ValueError("history index must be a list")

        metadata_records = []
        needs_rewrite = False
        for item in raw_records:
            if not isinstance(item, dict):
                needs_rewrite = True
                continue
            metadata = self._history_metadata_from_item(item, loaded=False)
            if not metadata:
                needs_rewrite = True
                continue
            if not os.path.exists(metadata['_file_path']):
                needs_rewrite = True
                continue
            metadata_records.append(metadata)

        metadata_records.sort(key=lambda x: x['timestamp'], reverse=True)
        actual_files = {
            name for name in os.listdir(history_dir)
            if name.startswith('history_') and name.endswith('.json')
        }
        indexed_files = {
            os.path.basename(record['_file_path']) for record in metadata_records
        }
        if actual_files != indexed_files:
            raise ValueError("history index out of sync")
        if needs_rewrite:
            self._persist_history_index(metadata_records)
            logger.info("历史索引已清理失效项")
        return metadata_records

    def _read_history_records(self):
        """同步读取历史记录元数据，供后台线程调用。"""
        started_at = time.perf_counter()
        try:
            if os.path.exists(history_index_file):
                records = self._load_history_metadata_index()
                log_event(
                    logging.INFO,
                    "history_load_done",
                    source="index",
                    count=len(records),
                    duration_ms=elapsed_ms(started_at)
                )
            else:
                records = self._rebuild_history_index()
                log_event(
                    logging.INFO,
                    "history_load_done",
                    source="rebuild",
                    count=len(records),
                    duration_ms=elapsed_ms(started_at)
                )
        except Exception as e:
            logger.warning(
                build_log_message(
                    "history_load_retry_rebuild",
                    error=e,
                    duration_ms=elapsed_ms(started_at)
                ),
                exc_info=True
            )
            try:
                records = self._rebuild_history_index()
            except Exception as rebuild_error:
                logger.error(
                    build_log_message(
                        "history_load_failed",
                        error=rebuild_error,
                        duration_ms=elapsed_ms(started_at)
                    ),
                    exc_info=True
                )
                raise RuntimeError("历史记录加载失败，索引读取与扫描重建均未成功") from rebuild_error
        return records

    def _read_full_history_record(self, record_id):
        """同步读取单条完整历史记录，供后台线程调用。"""
        for record in self.history_records:
            if record.get('id') == record_id:
                file_path = record.get('_file_path')
                if not file_path or not os.path.exists(file_path):
                    raise FileNotFoundError(f"历史记录文件不存在: {record_id}")
                with open(file_path, 'r', encoding='utf-8') as f:
                    return json.load(f)
        raise FileNotFoundError(f"未找到历史记录: {record_id}")

    def _apply_history_records(self, records, *, show_feedback=False):
        """将历史记录数据应用到 UI。"""
        self.history_records = records or []
        self._history_cache = {}
        self.update_history_list()
        self._refresh_history_tab_title()
        if show_feedback and hasattr(self, '_history_count_label'):
            self._history_count_label.setText("已刷新 ✓")
            QTimer.singleShot(1500, self.update_history_list)

    def _on_history_reload_done(self, records, *, show_feedback=False):
        self._apply_history_records(records, show_feedback=show_feedback)
        QTimer.singleShot(0, self._maybe_run_deferred_history_reload)

    def _on_history_reload_error(self, err):
        logger.error(f"历史记录加载失败: {err}")
        self._show_soft_notice(
            "历史记录加载失败",
            level="error",
            detail="请检查 history 目录或索引文件后重试",
            timeout_ms=5000
        )
        self._set_history_export_buttons_enabled(False)
        if hasattr(self, '_history_count_label'):
            self._history_count_label.setText("加载失败，请检查历史文件")
        if hasattr(self, 'history_detail'):
            set_message_html(
                self.history_detail,
                "历史记录加载失败，请检查 history 目录或索引文件",
                color="#c62828",
                padding="20px"
            )
        if not self.history_records:
            self._history_cache = {}
            if hasattr(self, 'history_list'):
                self.update_history_list()
            self._refresh_history_tab_title()
        QMessageBox.critical(self, "失败", f"加载历史记录失败：\n{err}")
        QTimer.singleShot(0, self._maybe_run_deferred_history_reload)

    def _start_history_reload(self, *, show_feedback=True):
        if self._history_disk_tasks_busy():
            logger.info("历史记录仍在写入或删除中，延后执行刷新")
            self._request_history_reload_after_disk_tasks(show_feedback=show_feedback)
            return
        if self._thread_is_running("_history_load_thread"):
            logger.info("历史记录正在加载中，已登记一次后续刷新")
            self._request_history_reload_after_disk_tasks(show_feedback=show_feedback)
            return
        if hasattr(self, '_history_count_label'):
            self._history_count_label.setText("加载中...")
        self._run_background_task(
            "_history_load_thread",
            self._read_history_records,
            lambda records, _show=show_feedback: self._on_history_reload_done(records, show_feedback=_show),
            name="历史记录加载",
            on_error=self._on_history_reload_error
        )

    def _load_history_detail_task(self, record_id):
        full_record = self._read_full_history_record(record_id)
        return {"record_id": record_id, "record": full_record}

    def _resolve_history_template_html(self, record):
        template_html = record.get('template_snapshot_html') or ''
        if template_html:
            return template_html
        template_path = record.get('template_path') or ''
        if template_path and os.path.exists(template_path):
            return read_docx_template_as_html(template_path) or ''
        return ''

    def _render_history_detail_record(self, record_id, full_record):
        self._history_current_result = full_record.get('result', '')
        self._history_current_target = full_record.get('target', '')
        self._history_current_content_format = self._infer_history_content_format(full_record)
        self._history_current_template_path = full_record.get('template_path') or ''
        self._history_current_template_html = self._resolve_history_template_html(full_record)
        self._set_history_export_buttons_enabled(bool(self._history_current_result))
        sources_md = build_sources_markdown(full_record.get("search_sources") or [])
        sources_section = f"{sources_md}\n\n---\n\n" if sources_md else ""
        meta_md = (
            f"**调研对象**: {full_record.get('target', '')}\n\n"
            f"**规格型号**: {full_record.get('spec_model') or '（未填写）'}\n\n"
            f"**结构模板**: {full_record.get('template_name') or '内置默认模板'}\n\n"
            f"**自定义提示词**: {full_record.get('custom') or '（未填写）'}\n\n"
            "---\n\n"
            f"{sources_section}"
        )
        if self._history_current_content_format == "html":
            meta_html = render_markdown(meta_md)
            result_html = normalize_template_html_content(
                full_record.get('result', ''),
                self._history_current_template_html
            )
            body_match = re.search(r"<body[^>]*>(.*?)</body>", result_html, flags=re.IGNORECASE | re.DOTALL)
            result_body = body_match.group(1) if body_match else result_html
            self.history_detail.setHtml(self._build_template_preview_html(meta_html + result_body, scale=0.9))
        else:
            set_markdown_html(self.history_detail, meta_md + full_record.get('result', ''))

    def _load_requested_history_detail(self):
        record_id = self._history_requested_detail_id
        if not record_id:
            return
        cached = self._history_cache.get(record_id)
        if cached:
            self._render_history_detail_record(record_id, cached)
            return
        if self._thread_is_running("_history_detail_thread"):
            return
        self._run_background_task(
            "_history_detail_thread",
            lambda rid=record_id: self._load_history_detail_task(rid),
            self._on_history_detail_loaded,
            name="历史详情加载",
            on_error=self._on_history_detail_error
        )

    def _on_history_detail_loaded(self, payload):
        record_id = payload["record_id"]
        full_record = payload["record"]
        self._history_cache[record_id] = full_record
        for record in self.history_records:
            if record.get('id') == record_id:
                record['_loaded'] = True
                break
        if record_id != self._history_requested_detail_id:
            QTimer.singleShot(0, self._load_requested_history_detail)
            return
        self._render_history_detail_record(record_id, full_record)
        QTimer.singleShot(0, self._load_requested_history_detail)

    def _on_history_detail_error(self, err):
        logger.error(f"历史详情加载失败: {err}")
        self._show_soft_notice(
            "历史详情加载失败",
            level="error",
            detail="请重新选择记录或稍后重试",
            timeout_ms=5000
        )
        self._set_history_export_buttons_enabled(False)
        if self._history_requested_detail_id and self._history_requested_detail_id in self._history_cache:
            QTimer.singleShot(0, self._load_requested_history_detail)
            return
        QTimer.singleShot(0, lambda: set_message_html(self.history_detail, "加载记录失败，请重试", padding="20px"))

    def _start_export_task(self, export_name, content, path, export_func, *, log_prefix=None):
        prefix = log_prefix or export_name
        started_at = time.perf_counter()
        log_event(
            logging.INFO,
            "export_start",
            export_name=export_name,
            prefix=prefix,
            path=path,
            chars=len(content or "")
        )

        def _task():
            export_func(content, path)
            return {
                "export_name": export_name,
                "path": path,
                "log_prefix": prefix,
                "duration_ms": elapsed_ms(started_at)
            }

        started = self._run_background_task(
            "_export_thread",
            _task,
            self._on_export_done,
            name=f"{prefix}导出",
            on_error=lambda err, _name=export_name, _prefix=prefix: self._on_export_error(_name, _prefix, err)
        )
        if not started:
            QMessageBox.warning(self, "提示", "已有导出任务正在进行中，请稍后再试。")

    def _on_export_done(self, payload):
        export_name = payload["export_name"]
        path = payload["path"]
        prefix = payload["log_prefix"]
        log_event(
            logging.INFO,
            "export_done",
            export_name=export_name,
            prefix=prefix,
            path=path,
            duration_ms=payload.get("duration_ms")
        )
        self._show_soft_notice(f"{export_name}已导出到：{path}", level="success", timeout_ms=5000)

    def _on_export_error(self, export_name, prefix, err):
        logger.error(
            build_log_message(
                "export_failed",
                export_name=export_name,
                prefix=prefix,
                error=err
            )
        )
        self._show_soft_notice(
            f"{export_name}导出失败",
            level="error",
            detail="请检查目标文件是否被占用，或稍后重试",
            timeout_ms=5000
        )
        QMessageBox.critical(self, "失败", f"{export_name}导出失败：\n{err}")

    def _write_history_snapshot(self, history_item, records_snapshot):
        started_at = time.perf_counter()
        history_file = self._history_file_path(history_item['id'])
        with open(history_file, 'w', encoding='utf-8') as f:
            json.dump(history_item, f, ensure_ascii=False, indent=2)
        self._persist_history_index(records_snapshot)
        log_event(
            logging.INFO,
            "history_snapshot_written",
            history_id=history_item['id'],
            target=history_item.get("target"),
            duration_ms=elapsed_ms(started_at)
        )

    def _enqueue_history_write(self, task_name, task):
        self._pending_history_writes.append((task_name, task))
        self._start_next_history_write()

    def _start_next_history_write(self):
        if self._thread_is_running("_history_write_thread") or not self._pending_history_writes:
            return
        task_name, task = self._pending_history_writes.pop(0)
        self._run_background_task(
            "_history_write_thread",
            task,
            self._on_history_write_done,
            name=task_name,
            on_error=lambda err, _name=task_name: self._on_history_write_error(_name, err)
        )

    def _on_history_write_done(self, _result):
        self._start_next_history_write()
        self._maybe_run_deferred_history_reload()

    def _on_history_write_error(self, task_name, err):
        logger.warning(f"{task_name}失败: {err}")
        self._start_next_history_write()
        self._maybe_run_deferred_history_reload()

    def save_history(
        self,
        target,
        spec_model,
        custom,
        result,
        procurement_type="物资类采购",
        request_id=None,
        search_sources=None,
        template_id="",
        template_name="",
        template_source="",
        template_snapshot="",
        content_format="markdown",
        render_pipeline="default_markdown",
        template_snapshot_html="",
        template_path=""
    ):
        """保存调研历史记录"""
        history_item = {
            "id": str(datetime.datetime.now().timestamp()),
            "timestamp": datetime.datetime.now().isoformat(),
            "target": target,
            "spec_model": spec_model,
            "custom": custom,
            "result": result,
            "procurement_type": procurement_type,
            "search_sources": search_sources or [],
            "template_id": template_id or "",
            "template_name": template_name or "",
            "template_source": template_source or "",
            "template_snapshot": template_snapshot or "",
            "content_format": content_format or "markdown",
            "render_pipeline": render_pipeline or "default_markdown",
            "template_snapshot_html": template_snapshot_html or "",
            "template_path": template_path or ""
        }

        metadata = self._history_metadata_from_item(history_item, loaded=True)
        self.history_records.insert(0, metadata)
        self._history_cache[history_item['id']] = history_item
        self._last_history_id = history_item['id']
        log_event(
            logging.INFO,
            "history_save_queued",
            request_id=request_id,
            history_id=history_item['id'],
            target=target,
            procurement_type=procurement_type,
            template_id=template_id,
            template_name=template_name,
            result_chars=len(result or "")
        )

        if hasattr(self, 'history_list'):
            self.update_history_list()
        self._refresh_history_tab_title()
        records_snapshot = [dict(record) for record in self.history_records]
        self._enqueue_history_write(
            "历史记录写入",
            lambda item=dict(history_item), records=records_snapshot: self._write_history_snapshot(item, records)
        )

    def _apply_history_record_to_form(self, record):
        """将历史记录回填到调研设置页。"""
        self.target_edit.setText(record.get('target', ''))
        self.spec_model_edit.setText(record.get('spec_model', ''))
        self.custom_edit.setText(
            join_text_items(split_text_items(record.get('custom', ''), (CUSTOM_TEXT_DELIMITER, "\n")), CUSTOM_TEXT_DELIMITER)
        )

        ptype = record.get('procurement_type', '物资类采购')
        if ptype == "服务类采购":
            self._radio_service.setChecked(True)
        else:
            self._radio_goods.setChecked(True)
        if hasattr(self, 'structure_template_combo'):
            self._refresh_structure_template_combo(preferred_id=record.get('template_id'))

        if hasattr(self, '_custom_chip_btns'):
            custom_tags = set(split_text_items(record.get('custom', ''), (CUSTOM_TEXT_DELIMITER, "\n")))
            self._set_buttons_checked_silently(self._custom_chip_btns, selected_texts=custom_tags)

        self.tabs.setCurrentIndex(1)
        self._show_soft_notice("已加载历史记录到调研设置", level="info")

    def _load_history_edit_task(self, record_id):
        full_record = self._read_full_history_record(record_id)
        return {"record_id": record_id, "record": full_record}

    def _on_history_edit_record_loaded(self, payload):
        record_id = payload["record_id"]
        record = payload["record"]
        self._history_cache[record_id] = record
        if hasattr(self, '_hist_edit_btn'):
            self._hist_edit_btn.setEnabled(True)
        for item in self.history_records:
            if item.get('id') == record_id:
                item['_loaded'] = True
                break
        self._apply_history_record_to_form(record)

    def _on_history_edit_record_error(self, err):
        logger.error(f"历史记录编辑加载失败: {err}")
        if hasattr(self, '_hist_edit_btn'):
            self._hist_edit_btn.setEnabled(True)
        self._show_soft_notice(
            "加载历史记录失败",
            level="error",
            detail="无法回填到调研设置页，请稍后重试",
            timeout_ms=5000
        )
        QMessageBox.warning(self, "提示", f"加载历史记录失败，请重试：\n{err}")

    def _delete_history_task(self, record_id, records_snapshot):
        history_file = self._history_file_path(record_id)
        if os.path.exists(history_file):
            os.remove(history_file)
        self._persist_history_index(records_snapshot)
        return {"record_id": record_id}

    def _on_history_deleted(self, payload):
        record_id = payload["record_id"]
        logger.info(f"删除历史记录: {record_id}")
        self._maybe_run_deferred_history_reload()
        self._show_soft_notice("历史记录已删除", level="success")

    def _on_history_delete_error(self, record_id, err):
        logger.error(f"删除历史记录失败: {err}")
        self._start_history_reload(show_feedback=False)
        self._show_soft_notice(
            "历史记录删除失败",
            level="error",
            detail="列表已尝试刷新，请稍后重试",
            timeout_ms=5000
        )
        QMessageBox.critical(self, "错误", f"删除失败: {err}")

    def history_tab(self):
        """历史记录选项卡"""
        widget = QWidget()
        widget.setObjectName("history_tab_page")
        layout = QVBoxLayout()
        layout.setContentsMargins(16, 12, 16, 12)

        splitter = QSplitter(Qt.Horizontal)

        # 左侧：记录列表 + 操作按钮
        left_widget = QWidget()
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 8, 0)

        history_group = QGroupBox("历史调研记录")
        history_layout = QVBoxLayout()

        # ── 搜索框 ────────────────────────────────────────────────
        self.history_search = QLineEdit()
        self.history_search.setPlaceholderText("搜索采购标的…")
        self.history_search.setClearButtonEnabled(True)
        # 防抖：输入停顿 150ms 后才刷新列表，避免大量记录时每键触发全量渲染
        self._search_debounce = QTimer(self)
        self._search_debounce.setSingleShot(True)
        self._search_debounce.setInterval(150)
        self._search_debounce.timeout.connect(self.update_history_list)
        self.history_search.textChanged.connect(lambda _: self._search_debounce.start())
        history_layout.addWidget(self.history_search)

        # 条数统计标签
        self._history_count_label = QLabel("共 0 条记录")
        self._history_count_label.setStyleSheet("color: #90a4ae; font-size: 9pt; padding: 0 2px;")
        history_layout.addWidget(self._history_count_label)

        self.history_list = QListWidget()
        history_list_palette = self.history_list.palette()
        history_list_palette.setColor(QPalette.Base, QColor(255, 255, 255))
        history_list_palette.setColor(QPalette.Window, QColor(255, 255, 255))
        self.history_list.setPalette(history_list_palette)
        self.history_list.viewport().setAutoFillBackground(True)
        self.history_list.viewport().setPalette(history_list_palette)
        self.history_list.itemClicked.connect(self.on_history_item_clicked)
        history_layout.addWidget(self.history_list)

        btn_layout = QHBoxLayout()

        reload_btn = QPushButton("刷新记录")
        reload_btn.setObjectName("secondary_btn")
        reload_btn.setToolTip("重新从磁盘加载所有历史记录")
        reload_btn.clicked.connect(self.on_reload_history)

        self._hist_edit_btn = QPushButton("编辑并重新调研")
        self._hist_edit_btn.setToolTip("将此条记录的设置填入调研设置页")
        self._hist_edit_btn.setEnabled(False)
        self._hist_edit_btn.clicked.connect(self.on_edit_history)

        self._hist_delete_btn = QPushButton("删除记录")
        self._hist_delete_btn.setObjectName("cancel_btn")
        self._hist_delete_btn.setToolTip("永久删除选中的历史记录")
        self._hist_delete_btn.setEnabled(False)
        self._hist_delete_btn.clicked.connect(self.on_delete_history)

        btn_layout.addWidget(reload_btn)
        btn_layout.addWidget(self._hist_edit_btn)
        btn_layout.addWidget(self._hist_delete_btn)

        history_layout.addLayout(btn_layout)
        history_group.setLayout(history_layout)
        left_layout.addWidget(history_group)

        # 右侧：记录详情（支持 Markdown 渲染）
        right_widget = QWidget()
        right_layout = QVBoxLayout(right_widget)
        right_layout.setContentsMargins(8, 0, 0, 0)

        detail_group = QGroupBox("记录详情")
        detail_layout = QVBoxLayout()

        self.history_detail = QTextBrowser()
        self.history_detail.setOpenExternalLinks(True)
        self._install_chinese_context_menu(self.history_search, self.history_detail)
        set_message_html(
            self.history_detail,
            "点击左侧记录查看详细报告内容",
            color="#b0bec5",
            margin_top="40px",
            align="center"
        )
        detail_layout.addWidget(self.history_detail)

        # 详情面板导出按钮
        detail_btn_layout = QHBoxLayout()
        self._hist_export_word_btn = QPushButton("导出 Word")
        self._hist_export_word_btn.setToolTip("将当前查看的历史报告导出为 Word 文档")
        self._hist_export_word_btn.setEnabled(False)
        self._hist_export_word_btn.clicked.connect(self.on_history_export_word)
        self._hist_export_pdf_btn = QPushButton("导出 PDF")
        self._hist_export_pdf_btn.setToolTip("将当前查看的历史报告导出为 PDF 文档")
        self._hist_export_pdf_btn.setEnabled(False)
        self._hist_export_pdf_btn.clicked.connect(self.on_history_export_pdf)
        detail_btn_layout.addStretch()
        detail_btn_layout.addWidget(self._hist_export_word_btn)
        detail_btn_layout.addWidget(self._hist_export_pdf_btn)
        detail_layout.addLayout(detail_btn_layout)

        detail_group.setLayout(detail_layout)
        right_layout.addWidget(detail_group)

        splitter.addWidget(left_widget)
        splitter.addWidget(right_widget)
        splitter.setStretchFactor(0, 38)   # 左侧列表约 38% 宽
        splitter.setStretchFactor(1, 62)   # 右侧详情约 62% 宽

        layout.addWidget(splitter)
        widget.setLayout(layout)

        # 更新历史记录列表
        self.update_history_list()

        return widget

    def update_history_list(self):
        """更新历史记录列表（支持关键词过滤 + 采购类型彩色标识）。"""
        self.history_list.clear()
        # 列表刷新时禁用需要选中的操作按钮
        if hasattr(self, '_hist_edit_btn'):
            self._hist_edit_btn.setEnabled(False)
        if hasattr(self, '_hist_delete_btn'):
            self._hist_delete_btn.setEnabled(False)
        self._set_history_export_buttons_enabled(False)

        kw = getattr(self, 'history_search', None)
        kw = kw.text().strip().lower() if kw else ''

        for record in self.history_records:
            # 关键词过滤（忽略大小写）
            if kw and kw not in record['target'].lower():
                continue
            ptype = record.get('procurement_type', '物资类采购')
            tag   = '[服务]' if ptype == '服务类采购' else '[物资]'
            item_text = f"{tag} {record['timestamp'][:16]}  {record['target']}"
            item = QListWidgetItem(item_text)
            item.setData(1, record['id'])
            # 物资：绿色  服务：蓝色
            color = QColor(0x19, 0x76, 0xD2) if ptype == '服务类采购' else QColor(0x2e, 0x7d, 0x32)
            item.setForeground(color)
            self.history_list.addItem(item)

        # 空状态提示：列表无内容时显示引导文案
        if self.history_list.count() == 0:
            if kw:
                placeholder = QListWidgetItem("未找到匹配的记录，请尝试其他关键词")
            else:
                placeholder = QListWidgetItem("暂无历史记录，快去「调研设置」开始第一次调研吧 🔍")
            placeholder.setForeground(QColor(0xb0, 0xbe, 0xc5))
            placeholder.setFlags(Qt.NoItemFlags)  # 不可选中、不可点击
            self.history_list.addItem(placeholder)

        # 更新条数标签
        if hasattr(self, '_history_count_label'):
            shown = sum(
                1 for i in range(self.history_list.count())
                if self.history_list.item(i).flags() != Qt.NoItemFlags
            )
            total = len(self.history_records)
            if kw:
                self._history_count_label.setText(f"找到 {shown} 条 / 共 {total} 条")
            else:
                self._history_count_label.setText(f"共 {total} 条记录")

    def on_history_item_clicked(self, item):
        """点击历史记录项，渲染 Markdown 到详情面板（懒加载完整记录）"""
        record_id = item.data(1)
        if record_id is None:
            return
        self._history_requested_detail_id = record_id
        if hasattr(self, '_hist_edit_btn'):
            self._hist_edit_btn.setEnabled(True)
        if hasattr(self, '_hist_delete_btn'):
            self._hist_delete_btn.setEnabled(True)
        self._history_current_result = ''
        self._history_current_target = ''
        self._set_history_export_buttons_enabled(False)
        cached = self._history_cache.get(record_id)
        if cached:
            self._render_history_detail_record(record_id, cached)
            return
        set_message_html(self.history_detail, "正在加载记录详情...", color="#546e7a", padding="20px")
        if self._thread_is_running("_history_detail_thread"):
            return
        self._load_requested_history_detail()

    def on_history_export_word(self):
        """从历史记录导出 Word"""
        if not getattr(self, '_history_current_result', ''):
            QMessageBox.warning(self, "提示", "请先点击选择一条历史记录")
            return
        target = getattr(self, '_history_current_target', '报告')
        path = choose_export_file(self, "保存Word", target, "docx", "Word Files (*.docx)")
        if not path:
            return
        self._start_export_task(
            "Word",
            self._history_current_result,
            path,
            (lambda content, output_path, _tpl=getattr(self, "_history_current_template_path", ""), _html=getattr(self, "_history_current_template_html", ""): export_html_to_word(content, output_path, _tpl, _html))
            if getattr(self, "_history_current_content_format", "markdown") == "html"
            else export_markdown_to_word,
            log_prefix="历史记录Word"
        )

    def on_history_export_pdf(self):
        """从历史记录导出 PDF"""
        if not getattr(self, '_history_current_result', ''):
            QMessageBox.warning(self, "提示", "请先点击选择一条历史记录")
            return
        target = getattr(self, '_history_current_target', '报告')
        path = choose_export_file(self, "保存PDF", target, "pdf", "PDF Files (*.pdf)")
        if not path:
            return
        self._start_export_task(
            "PDF",
            self._history_current_result,
            path,
            export_html_to_pdf if getattr(self, "_history_current_content_format", "markdown") == "html" else export_markdown_to_pdf,
            log_prefix="历史记录PDF"
        )

    def on_reload_history(self):
        """刷新历史记录"""
        self._start_history_reload(show_feedback=True)

    def on_edit_history(self):
        """编辑并重新调研"""
        selected_item = self.history_list.currentItem()
        if not selected_item:
            QMessageBox.warning(self, "提示", "请选择一条历史记录")
            return

        record_id = selected_item.data(1)
        if not record_id:
            return
        record = self._history_cache.get(record_id)
        if record:
            self._apply_history_record_to_form(record)
            return

        if hasattr(self, '_hist_edit_btn'):
            self._hist_edit_btn.setEnabled(False)
        started = self._run_background_task(
            "_history_edit_thread",
            lambda rid=record_id: self._load_history_edit_task(rid),
            self._on_history_edit_record_loaded,
            name="历史编辑加载",
            on_error=self._on_history_edit_record_error
        )
        if not started:
            if hasattr(self, '_hist_edit_btn'):
                self._hist_edit_btn.setEnabled(True)
            QMessageBox.warning(self, "提示", "历史记录正在加载中，请稍后再试。")

    # ── 胶囊与文本框交互 ─────────────────────────────────────────

    def _set_plain_text_silently(self, text_edit, text):
        """静默更新文本框内容，避免触发联动信号。"""
        text_edit.blockSignals(True)
        if hasattr(text_edit, 'setPlainText'):
            text_edit.setPlainText(text)
        else:
            text_edit.setText(text)
        text_edit.blockSignals(False)

    def _set_buttons_checked_silently(self, buttons, *, checked=None, selected_texts=None):
        """静默批量更新按钮选中状态。"""
        selected_set = None if selected_texts is None else set(selected_texts)
        for btn in buttons:
            btn.blockSignals(True)
            if selected_set is not None:
                btn.setChecked(btn.text() in selected_set)
            else:
                btn.setChecked(bool(checked))
            btn.blockSignals(False)

    def _get_checked_button_texts(self, buttons):
        """获取当前选中的按钮文本。"""
        return [btn.text() for btn in buttons if btn.isChecked()]

    def _on_custom_chip_toggled(self, btn, checked):
        """单个胶囊切换：追加或移除对应标签，不覆盖手动输入内容。"""
        tag = btn.text()
        self._set_plain_text_silently(
            self.custom_edit,
            toggle_text_item(
                self.custom_edit.toPlainText(),
                tag,
                CUSTOM_TEXT_DELIMITER,
                checked,
                split_delimiters=(CUSTOM_TEXT_DELIMITER, "\n")
            )
        )

    def _select_all_custom_chips(self):
        """全选补充要求胶囊并同步文本框。"""
        self._set_buttons_checked_silently(self._custom_chip_btns, checked=True)
        self.custom_edit.setText(join_text_items((b.text() for b in self._custom_chip_btns), CUSTOM_TEXT_DELIMITER))

    def _clear_custom_chips(self):
        """清空补充要求胶囊选中状态及文本框。"""
        self._set_buttons_checked_silently(self._custom_chip_btns, checked=False)
        self.custom_edit.clear()

    def _validate_word_count_realtime(self, text):
        """实时校验目标字数输入格式，格式错误时通过控件提示。"""
        if not hasattr(self, 'word_count_spin'):
            return
        t = text.strip()
        ok = validate_word_count_input(t)
        if not t or ok:
            self.word_count_spin.setToolTip("整数或范围，如 3000 或 3000-5000")
            self.word_count_spin.setStyleSheet("")
        else:
            self.word_count_spin.setToolTip(
                f"格式错误，请输入整数或范围（如 3000 或 3000-5000），有效区间 {WORD_COUNT_MIN}~{WORD_COUNT_MAX}"
            )
            self.word_count_spin.setStyleSheet("border: 1px solid #c62828;")

    def _remember_custom_word_count(self, text):
        """仅在自定义字数模式下记住用户输入，切回时恢复。"""
        if not hasattr(self, 'template_combo'):
            return
        if self.template_combo.currentText() == "用户自定义字数":
            self._custom_word_count_value = text

    def _update_supplier_count_controls(self):
        """根据采购类型与模板说明调研厂家数量是否参与提示词。"""
        if not hasattr(self, 'supplier_count_combo'):
            return

        is_service = self._current_procurement_type() == "服务类采购"
        self.supplier_count_combo.setEnabled(True)
        if is_service:
            tooltip = "设置本次报告优先调研的服务商数量（最少3家）"
        else:
            tooltip = "设置本次报告优先调研的供应商/厂家数量（最少3家）"

        self.supplier_count_combo.setToolTip(tooltip)

    def _current_procurement_type(self):
        return "服务类采购" if getattr(self, '_radio_service', None) and self._radio_service.isChecked() else "物资类采购"

    def _refresh_structure_template_combo(self, preferred_id=None):
        if not hasattr(self, 'structure_template_combo'):
            return
        procurement_type = self._current_procurement_type()
        preferred_id = preferred_id or getattr(self, "_selected_structure_template_id", "")
        templates = self.template_manager.list_templates(procurement_type)
        if not any(item.get("id") == preferred_id for item in templates):
            preferred_id = self.template_manager.default_template_id(procurement_type)

        combo = self.structure_template_combo
        combo.blockSignals(True)
        combo.clear()
        selected_index = 0
        for idx, item in enumerate(templates):
            prefix = "内置" if item.get("source") == "builtin" else "用户"
            combo.addItem(f"{item.get('name', '未命名模板')} [{prefix}]", item)
            if item.get("id") == preferred_id:
                selected_index = idx
        if combo.count():
            combo.setCurrentIndex(selected_index)
            current = combo.itemData(selected_index)
            if isinstance(current, dict):
                self._selected_structure_template_id = current.get("id") or ""
        combo.blockSignals(False)
        self._on_structure_template_changed(combo.currentIndex())

    def _on_structure_template_changed(self, index):
        if not hasattr(self, 'structure_template_combo') or index < 0:
            return
        data = self.structure_template_combo.itemData(index)
        if isinstance(data, dict):
            self._selected_structure_template_id = data.get("id") or ""
            is_user_template = data.get("source") == "user"
            if hasattr(self, "rename_template_btn"):
                self.rename_template_btn.setEnabled(is_user_template)
            if hasattr(self, "delete_template_btn"):
                self.delete_template_btn.setEnabled(is_user_template)
            if hasattr(self, "template_manage_btn"):
                self.template_manage_btn.setEnabled(True)
                self.template_manage_btn.setToolTip(
                    "重命名或删除当前用户模板" if is_user_template else "内置模板可预览，不能重命名或删除"
                )

    def _current_structure_template(self):
        procurement_type = self._current_procurement_type()
        data = None
        if hasattr(self, 'structure_template_combo'):
            data = self.structure_template_combo.currentData()
        if isinstance(data, dict):
            return self.template_manager.get_template(data.get("id"), procurement_type)
        return self.template_manager.get_template(getattr(self, "_selected_structure_template_id", ""), procurement_type)

    def _read_current_structure_template_for_ui(self):
        template = self._current_structure_template()
        try:
            payload = self.template_manager.read_template_payload(template)
            content = self.template_manager.template_snapshot(template, payload.get("template_markdown"))
            if payload.get("content_format") == "html":
                return template, payload.get("template_html") or markdown_to_template_html(content), "html"
        except Exception as e:
            logger.warning(f"读取结构模板预览失败: {e}")
            QMessageBox.warning(self, "模板不可用", f"无法读取该模板：\n{e}")
            return None, "", "markdown"
        return template, content, "markdown"

    def upload_structure_template(self):
        procurement_type = self._current_procurement_type()
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择报告结构模板",
            self.app_dir,
            "Word 模板 (*.docx)"
        )
        if not path:
            return
        try:
            metadata, content = self.template_manager.import_docx(path, procurement_type)
        except Exception as e:
            logger.warning(f"上传结构模板失败: {e}")
            QMessageBox.warning(self, "模板上传失败", f"无法导入该模板：\n{e}")
            return
        self._selected_structure_template_snapshot = content
        self._refresh_structure_template_combo(preferred_id=metadata.get("id"))
        self._show_soft_notice(
            "模板上传成功",
            level="success",
            detail=f"已添加：{metadata.get('name', '')}",
            timeout_ms=3000
        )

    def preview_structure_template(self):
        template, content, content_format = self._read_current_structure_template_for_ui()
        if not template:
            return
        dialog = QDialog(self)
        dialog.setWindowTitle(f"模板预览 - {template.get('name') or '未命名模板'}")
        dialog.resize(860, 680)
        layout = QVBoxLayout(dialog)
        info = QLabel(
            f"模板名称：{template.get('name') or '未命名模板'}    "
            f"类型：{template.get('type') or '物资类采购'}    "
            f"来源：{'内置' if template.get('source') == 'builtin' else '用户上传'}"
        )
        info.setStyleSheet(f"color: {UI_THEME['source_muted']};")
        preview = PreviewTextBrowser()
        preview.setReadOnly(True)
        preview.setOpenExternalLinks(False)
        preview.setStyleSheet(
            f"QTextBrowser {{ border:1px solid {UI_THEME['preview_page_border']}; border-radius:6px; background-color:{UI_THEME['preview_bg']}; }}"
        )
        if content_format == "html":
            old_template_html = getattr(self, "result_template_html", "")
            self.result_template_html = content
            preview.setHtml(self._build_template_preview_html(content, scale=self._preview_scale_from_percent(90)))
            self.result_template_html = old_template_html
        else:
            preview.setHtml(
                self._build_preview_html(
                    "",
                    scale=self._preview_scale_from_percent(90),
                    body_html=render_markdown(content)
                )
            )
        self._install_chinese_context_menu(preview)
        buttons = QDialogButtonBox(QDialogButtonBox.Close)
        buttons.button(QDialogButtonBox.Close).setText("关闭")
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(info)
        layout.addWidget(preview, 1)
        layout.addWidget(buttons)
        dialog.exec_()

    def show_template_manage_menu(self):
        template = self._current_structure_template()
        is_user_template = template.get("source") == "user"
        menu = QMenu(self)
        menu.setStyleSheet(
            f"""
            QMenu {{
                background-color: {UI_THEME['panel_bg']};
                color: {UI_THEME['text']};
                border: 1px solid {UI_THEME['border']};
                padding: 4px;
            }}
            QMenu::item {{
                padding: 6px 26px 6px 18px;
            }}
            QMenu::item:selected {{
                background-color: {UI_THEME['panel_muted']};
            }}
            QMenu::item:disabled {{
                color: {UI_THEME['text_muted']};
                background-color: transparent;
            }}
            QMenu::separator {{
                height: 1px;
                background-color: {UI_THEME['border']};
                margin: 4px 8px;
            }}
            """
        )
        upload_action = menu.addAction("上传新模板")
        preview_action = menu.addAction("预览当前模板")
        menu.addSeparator()
        rename_action = menu.addAction("重命名模板")
        delete_action = menu.addAction("删除模板")
        rename_action.setEnabled(is_user_template)
        delete_action.setEnabled(is_user_template)
        if not is_user_template:
            disabled_note = menu.addAction("内置模板不可修改")
            disabled_note.setEnabled(False)
        selected = menu.exec_(
            self.template_manage_btn.mapToGlobal(QPoint(0, self.template_manage_btn.height()))
        )
        if selected == upload_action:
            self.upload_structure_template()
        elif selected == preview_action:
            self.preview_structure_template()
        elif selected == rename_action:
            self.rename_structure_template()
        elif selected == delete_action:
            self.delete_structure_template()

    def rename_structure_template(self):
        template = self._current_structure_template()
        if template.get("source") != "user":
            QMessageBox.information(self, "提示", "内置模板不能重命名。")
            return
        current_name = template.get("name") or ""
        new_name, ok = QInputDialog.getText(self, "重命名模板", "模板名称：", text=current_name)
        if not ok:
            return
        new_name = new_name.strip()
        try:
            metadata = self.template_manager.rename_template(template.get("id"), new_name)
        except Exception as e:
            QMessageBox.warning(self, "重命名失败", str(e))
            return
        self._refresh_structure_template_combo(preferred_id=metadata.get("id"))
        self._show_soft_notice("模板已重命名", level="success", detail=new_name, timeout_ms=3000)

    def delete_structure_template(self):
        template = self._current_structure_template()
        if template.get("source") != "user":
            QMessageBox.information(self, "提示", "内置模板不能删除。")
            return
        if QMessageBox.question(
            self,
            "确认删除模板",
            f"确定要删除模板「{template.get('name') or '未命名模板'}」吗？",
            QMessageBox.Yes | QMessageBox.No
        ) != QMessageBox.Yes:
            return
        try:
            removed = self.template_manager.delete_template(template.get("id"))
        except Exception as e:
            QMessageBox.warning(self, "删除失败", str(e))
            return
        self._refresh_structure_template_combo()
        self._show_soft_notice(
            "模板已删除",
            level="success",
            detail=removed.get("name") or "",
            timeout_ms=3000
        )

    def _set_history_export_buttons_enabled(self, enabled):
        """统一控制历史详情导出按钮状态。"""
        if hasattr(self, '_hist_export_word_btn'):
            self._hist_export_word_btn.setEnabled(enabled)
        if hasattr(self, '_hist_export_pdf_btn'):
            self._hist_export_pdf_btn.setEnabled(enabled)

    def on_template_changed(self, index):
        """当报告模板变化时，自动设置字数并控制输入框可用性"""
        template = self.template_combo.currentText()
        if template == "标准":
            self.word_count_spin.setText("3000-5000")
            self.word_count_spin.setEnabled(False)
        elif template == "详细":
            self.word_count_spin.setText("6000-8000")
            self.word_count_spin.setEnabled(False)
        elif template == "用户自定义字数":
            self.word_count_spin.setText(self._custom_word_count_value or "3000-5000")
            self.word_count_spin.setEnabled(True)
        self._update_supplier_count_controls()

    def on_delete_history(self):
        """删除历史记录"""
        selected_item = self.history_list.currentItem()
        if not selected_item:
            QMessageBox.warning(self, "提示", "请选择一条历史记录")
            return

        if QMessageBox.question(self, "确认", "确定要删除这条历史记录吗？",
                               QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return

        record_id = selected_item.data(1)
        if not record_id:
            return
        if self._thread_is_running("_history_delete_thread"):
            QMessageBox.warning(self, "提示", "已有删除任务正在进行中，请稍后再试。")
            return

        self.history_records = [r for r in self.history_records if r.get('id') != record_id]
        if record_id in self._history_cache:
            del self._history_cache[record_id]

        self.update_history_list()
        self._refresh_history_tab_title()
        set_message_html(
            self.history_detail,
            "点击左侧记录查看详细报告内容",
            color="#b0bec5",
            margin_top="40px",
            align="center"
        )
        self._history_current_result = ''
        self._history_current_target = ''
        if hasattr(self, '_hist_edit_btn'):
            self._hist_edit_btn.setEnabled(False)
        if hasattr(self, '_hist_delete_btn'):
            self._hist_delete_btn.setEnabled(False)

        records_snapshot = [dict(record) for record in self.history_records]
        started = self._run_background_task(
            "_history_delete_thread",
            lambda rid=record_id, records=records_snapshot: self._delete_history_task(rid, records),
            self._on_history_deleted,
            name="历史记录删除",
            on_error=lambda err, rid=record_id: self._on_history_delete_error(rid, err)
        )
        if not started:
            self._start_history_reload(show_feedback=False)
            QMessageBox.warning(self, "提示", "删除任务启动失败，已重新加载历史记录。")


# =========================
# MAIN
# =========================

def main():

    app = QApplication(sys.argv)

    window = MainWindow()

    window.show()

    try:
        return app.exec_()
    except KeyboardInterrupt:
        logger.info("收到控制台中断信号，程序准备退出")
        try:
            window.close()
        except Exception:
            pass
        app.quit()
        return 130
    
print("程序已退出")

if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        logger.info("启动阶段收到控制台中断信号，程序已退出")
        sys.exit(130)


