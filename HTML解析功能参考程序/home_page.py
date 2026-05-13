from PyQt5.QtWidgets import (
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QGridLayout,
    QLineEdit,
    QTextEdit,
    QPushButton,
    QLabel,
    QFileDialog,
    QComboBox,
    QMessageBox,
    QSizePolicy,
    QSplitter,
)
from PyQt5.QtCore import Qt, QThread, pyqtSignal, QPoint
from PyQt5.QtGui import QPainter, QPen, QBrush, QColor
import html
import os
import json
import re
from datetime import datetime
from ai_service import AIService
from file_handler import FileHandler
from app_paths import HISTORY_FILE, TEMPLATES_DIR

class StepArrow(QWidget):
    def __init__(self):
        super().__init__()
        self.setMinimumSize(18, 38)
        self.setSizePolicy(QSizePolicy.Fixed, QSizePolicy.Expanding)

    def paintEvent(self, event):
        palette = self.parent().palette() if self.parent() else self.palette()
        color = QColor(palette.highlight().color())
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        painter.setPen(QPen(color, 2))
        painter.setBrush(QBrush(color))

        center_x = self.width() // 2
        top = 2
        arrow_tip_y = self.height() - 4
        arrow_base_y = max(top + 8, arrow_tip_y - 8)

        painter.drawLine(center_x, top, center_x, arrow_base_y)
        painter.drawPolygon(
            QPoint(center_x, arrow_tip_y),
            QPoint(center_x - 5, arrow_base_y),
            QPoint(center_x + 5, arrow_base_y),
        )

class GenerateThread(QThread):
    finished = pyqtSignal(dict)
    content_update = pyqtSignal(str)  # 新增：内容更新信号

    def __init__(self, ai_service, prompt, reference_material, template_name, template_content, current_content=None):
        super().__init__()
        self.ai_service = ai_service
        self.prompt = prompt
        self.reference_material = reference_material
        self.template_name = template_name
        self.template_content = template_content
        self.current_content = current_content

    def run(self):
        # 定义回调函数，接收流式内容
        def stream_callback(result):
            if result.get("success") and "content" in result:
                # 发送内容更新信号
                self.content_update.emit(result["content"])

        # 调用流式AI服务生成内容
        result = self.ai_service.generate_content_stream(
            self.prompt,
            self.reference_material,
            self.template_name,
            self.template_content,
            self.current_content,
            callback=stream_callback
        )

        # 生成完成，发送完成信号
        self.finished.emit(result)

class HomePage(QWidget):
    def __init__(self):
        super().__init__()
        self.current_config_name = None  # 当前使用的配置名称
        self.ai_service = AIService()
        self.imported_file = None
        self.reference_material = None
        self.current_content = None  # 存储当前生成的内容
        self.current_task_id = None  # 当前任务ID
        self.current_task_name = None  # 当前任务名称
        self.current_base_task_name = None  # 当前任务基础名称
        self.task_history = []  # 任务历史记录
        self.theme_manager = None  # 主题管理器
        self.is_first_chunk = True  # 标记是否是第一个内容块（用于流式输出）
        self._template_content_cache = {}  # 模板内容缓存
        self.is_generating = False
        self.init_ui()
        self.load_templates()
        # 启动时自动创建一个默认任务，让用户可以直接开始填写
        self.current_task_id = f"task_{int(datetime.now().timestamp())}"
        self.current_task_name = "未命名任务"
        self.current_base_task_name = "未命名任务"
        self.update_task_status()
        self.update_button_states()
        self._refresh_overview()
    
    def set_config_name(self, config_name):
        """设置当前使用的配置名称"""
        self.current_config_name = config_name
        self.ai_service = AIService(config_name=config_name)
    
    def get_ai_service(self):
        """获取AI服务实例，确保使用当前配置"""
        if self.current_config_name:
            return AIService(config_name=self.current_config_name)
        return AIService()
        
    def init_ui(self):
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(12)

        self.content_splitter = QSplitter(Qt.Horizontal)
        self.content_splitter.setChildrenCollapsible(False)
        self.content_splitter.setHandleWidth(4)

        input_card = QWidget()
        input_card.setObjectName("panelCard")
        input_card.setMinimumWidth(420)
        input_layout = QVBoxLayout(input_card)
        input_layout.setContentsMargins(18, 18, 18, 18)
        input_layout.setSpacing(14)

        input_header_top = QHBoxLayout()
        input_header_top.setSpacing(12)

        input_header_layout = QVBoxLayout()
        input_header_layout.setSpacing(3)
        input_title = QLabel("任务输入")
        input_title.setObjectName("sectionTitle")
        input_desc = QLabel("按步骤操作：选择模板 → 填写项目信息 → 导入资料 → 生成文档")
        input_desc.setObjectName("metaText")
        input_desc.setWordWrap(True)
        input_header_layout.addWidget(input_title)
        input_header_layout.addWidget(input_desc)

        self.task_status_display = QLabel("待创建任务")
        self.task_status_display.setObjectName("statusChip")
        self.task_status_display.setAlignment(Qt.AlignCenter)

        input_header_top.addLayout(input_header_layout, 1)
        input_header_top.addWidget(self.task_status_display, 0, Qt.AlignTop)
        input_layout.addLayout(input_header_top)

        self.task_summary_label = QLabel("任务：未创建  |  模板：未选择  |  资料：未导入")
        self.task_summary_label.setObjectName("metaText")
        self.task_summary_label.setWordWrap(True)
        input_layout.addWidget(self.task_summary_label)

        form_body_layout = QGridLayout()
        form_body_layout.setHorizontalSpacing(12)
        form_body_layout.setVerticalSpacing(8)
        form_body_layout.setColumnStretch(0, 0)
        form_body_layout.setColumnStretch(1, 1)
        form_body_layout.setRowStretch(4, 1)

        # ── 步骤 1：选择模板 ──
        self.template_section_label = self._create_field_label("① 选择模板")
        form_body_layout.addWidget(self.template_section_label, 0, 0, Qt.AlignTop)

        self.template_combo = QComboBox()
        self.template_combo.addItem("请选择模板...")
        self.template_combo.currentIndexChanged.connect(self.update_button_states)
        self.template_combo.currentIndexChanged.connect(self._refresh_overview)
        form_body_layout.addWidget(self.template_combo, 0, 1)
        form_body_layout.addWidget(self._create_step_arrow(), 1, 0, Qt.AlignHCenter)

        # ── 步骤 2：填写项目信息 ──
        self.project_name_label = self._create_field_label("② 项目名称")
        form_body_layout.addWidget(self.project_name_label, 2, 0, Qt.AlignTop)

        self.project_name_input = QLineEdit()
        self.project_name_input.setPlaceholderText("请输入项目名称（必填）")
        self.project_name_input.setMinimumHeight(42)
        self.project_name_input.textChanged.connect(self.update_button_states)
        self.project_name_input.textChanged.connect(self._on_project_name_changed)
        form_body_layout.addWidget(self.project_name_input, 2, 1)
        form_body_layout.addWidget(self._create_step_arrow(), 3, 0, Qt.AlignHCenter)

        self.prompt_section_label = self._create_field_label("③ 补充需求说明")
        prompt_step_cell = self._create_step_cell(self.prompt_section_label)
        form_body_layout.addWidget(prompt_step_cell, 4, 0)

        self.prompt_input = QTextEdit()
        self.prompt_input.setPlaceholderText("例如：根据采购需求和参考资料，生成技术规格书初稿。")
        self.prompt_input.setMinimumHeight(170)
        self.prompt_input.textChanged.connect(self.update_button_states)
        form_body_layout.addWidget(self.prompt_input, 4, 1)

        # ── 步骤 3：导入参考文件 ──
        self.file_section_label = self._create_field_label("④ 导入参考文件（可选）")
        form_body_layout.addWidget(self.file_section_label, 5, 0, Qt.AlignTop)

        file_layout = QHBoxLayout()
        file_layout.setSpacing(10)

        self.file_path_label = QLabel("未导入参考文件")
        self.file_path_label.setWordWrap(True)
        self.file_path_label.setMinimumHeight(42)
        self.file_path_label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        file_layout.addWidget(self.file_path_label, 1)

        self.btn_import = QPushButton("导入文件")
        self.btn_import.clicked.connect(self.import_file)
        file_layout.addWidget(self.btn_import)
        form_body_layout.addLayout(file_layout, 5, 1)

        # ── 操作按钮 ──
        self.action_section_label = self._create_field_label("⑤ 生成与导出")
        form_body_layout.addWidget(self._create_step_arrow(), 6, 0, Qt.AlignHCenter)
        form_body_layout.addWidget(self.action_section_label, 7, 0, Qt.AlignTop)

        action_layout = QHBoxLayout()
        action_layout.setSpacing(10)

        self.btn_create_task = QPushButton("新任务")
        self.btn_create_task.clicked.connect(self.create_task)
        action_layout.addWidget(self.btn_create_task)

        self.btn_close_task = QPushButton("完成并保存")
        self.btn_close_task.clicked.connect(self.close_task)
        action_layout.addWidget(self.btn_close_task)

        action_layout.addStretch()

        self.btn_generate = QPushButton("生成文档")
        self.btn_generate.clicked.connect(self.generate_document)
        action_layout.addWidget(self.btn_generate)

        self.btn_export = QPushButton("导出 Word")
        self.btn_export.clicked.connect(self.export_to_word)
        self.btn_export.setEnabled(False)
        action_layout.addWidget(self.btn_export)

        form_body_layout.addLayout(action_layout, 7, 1)
        input_layout.addLayout(form_body_layout, 1)

        preview_card = QWidget()
        preview_card.setObjectName("panelCard")
        preview_card.setMinimumWidth(460)
        preview_layout = QVBoxLayout(preview_card)
        preview_layout.setContentsMargins(18, 18, 18, 18)
        preview_layout.setSpacing(14)

        preview_header = QHBoxLayout()
        preview_header.setSpacing(12)

        preview_text_layout = QVBoxLayout()
        preview_text_layout.setSpacing(3)
        preview_title = QLabel("文档预览")
        preview_title.setObjectName("sectionTitle")
        preview_desc = QLabel("生成结果会实时显示在这里。")
        preview_desc.setObjectName("metaText")
        preview_desc.setWordWrap(True)
        preview_text_layout.addWidget(preview_title)
        preview_text_layout.addWidget(preview_desc)

        self.preview_status_label = QLabel("等待生成")
        self.preview_status_label.setObjectName("infoPill")
        self.preview_status_label.setAlignment(Qt.AlignCenter)
        self.preview_state_tone = "default"

        preview_header.addLayout(preview_text_layout, 1)
        preview_header.addWidget(self.preview_status_label, 0, Qt.AlignTop)
        preview_layout.addLayout(preview_header)

        self.preview_textedit = QTextEdit()
        self.preview_textedit.setReadOnly(True)
        self.preview_textedit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        preview_layout.addWidget(self.preview_textedit, 1)

        self.content_splitter.addWidget(input_card)
        self.content_splitter.addWidget(preview_card)
        self.content_splitter.setStretchFactor(0, 5)
        self.content_splitter.setStretchFactor(1, 6)
        self.content_splitter.setSizes([560, 720])

        layout.addWidget(self.content_splitter, 1)

        self._set_preview_placeholder()
        self.update_task_status()
        self.update_button_states()

    def _create_field_label(self, text):
        label = QLabel(text)
        label.setObjectName("stepLabel")
        label.setMinimumWidth(126)
        label.setMinimumHeight(32)
        label.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        return label

    def _set_step_label_enabled(self, label, enabled):
        label.setObjectName("stepLabel" if enabled else "stepLabelDisabled")
        label.style().unpolish(label)
        label.style().polish(label)
        label.update()

    def _update_step_states(self, has_template, has_project, has_detail):
        self._set_step_label_enabled(self.template_section_label, True)
        self._set_step_label_enabled(self.project_name_label, has_template)
        self._set_step_label_enabled(self.prompt_section_label, has_project)
        self._set_step_label_enabled(self.file_section_label, has_project)
        self._set_step_label_enabled(self.action_section_label, has_detail)

    def _create_step_arrow(self):
        return StepArrow()

    def _create_step_cell(self, label):
        cell = QWidget()
        layout = QVBoxLayout(cell)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(6)
        layout.addWidget(label)
        layout.addWidget(self._create_step_arrow(), 1, Qt.AlignHCenter)
        return cell

    def _set_reference_label(self, file_path):
        if file_path:
            display_name = os.path.basename(file_path)
            self.file_path_label.setText(f"已导入：{display_name}")
            self.file_path_label.setToolTip(file_path)
        else:
            self.file_path_label.setText("未导入参考文件")
            self.file_path_label.setToolTip("")

    def _get_palette(self):
        if self.theme_manager:
            return self.theme_manager.current_theme
        return {
            "card": "#ffffff",
            "card_alt": "#f8fafc",
            "border": "#d8dee8",
            "text": "#1f2937",
            "muted": "#6b7280",
            "accent": "#2563eb",
            "accent_soft": "#e8f0ff",
        }

    def _set_preview_placeholder(self):
        palette = self._get_palette()
        self.preview_textedit.setHtml(
            f"""
            <html>
            <body style="font-family:'Microsoft YaHei UI'; color:{palette['text']}; background:{palette['card']};">
                <div style="
                    margin:14px;
                    padding:34px 28px;
                    border:1px dashed {palette['border']};
                    border-radius:20px;
                    background:{palette['card_alt']};
                    text-align:center;
                ">
                    <div style="font-size:22px; font-weight:700; color:{palette['text']};">等待生成内容</div>
                    <div style="margin-top:10px; font-size:14px; color:{palette['muted']};">
                        创建任务后，补充需求说明、导入参考材料并选择模板，生成结果会实时显示在这里。
                    </div>
                </div>
            </body>
            </html>
            """
        )
        self._set_preview_state("等待生成", "default")

    def _set_loading_preview(self):
        palette = self._get_palette()
        self.preview_textedit.setHtml(
            f"""
            <html>
            <body style="font-family:'Microsoft YaHei UI'; color:{palette['text']}; background:{palette['card']};">
                <div style="
                    margin:14px;
                    padding:34px 28px;
                    border:1px solid {palette['border']};
                    border-radius:20px;
                    background:{palette['card_alt']};
                    text-align:center;
                ">
                    <div style="font-size:22px; font-weight:700; color:{palette['accent']};">正在生成文档...</div>
                    <div style="margin-top:10px; font-size:14px; color:{palette['muted']};">
                        AI 正在根据当前任务、模板和参考材料输出内容，右侧会持续刷新。
                    </div>
                </div>
            </body>
            </html>
            """
        )
        self._set_preview_state("生成中", "active")

    def _render_reference_preview(self, file_info, content):
        palette = self._get_palette()
        snippet = html.escape((content or "")[:800])
        return f"""
            <html>
            <body style="font-family:'Microsoft YaHei UI'; color:{palette['text']}; background:{palette['card']};">
                <div style="
                    margin:14px;
                    padding:22px;
                    border:1px solid {palette['border']};
                    border-radius:20px;
                    background:{palette['card_alt']};
                ">
                    <div style="font-size:20px; font-weight:700;">已载入参考材料</div>
                    <div style="margin-top:8px; color:{palette['muted']};">文件：{html.escape(file_info['name'])}</div>
                    <div style="margin-top:4px; color:{palette['muted']};">大小：{file_info['size_mb']} MB</div>
                    <div style="margin-top:16px; font-weight:700;">内容预览</div>
                    <pre style="
                        margin-top:8px;
                        white-space:pre-wrap;
                        word-break:break-word;
                        padding:14px;
                        background:{palette['card']};
                        border:1px solid {palette['border']};
                        border-radius:14px;
                        color:{palette['text']};
                    ">{snippet}</pre>
                </div>
            </body>
            </html>
        """

    def _set_preview_state(self, text, tone="default"):
        self.preview_state_tone = tone
        self.preview_status_label.setText(text)
        if self.theme_manager:
            self.preview_status_label.setStyleSheet(self.theme_manager.get_status_badge_style(tone))

    def _refresh_overview(self):
        task_name = self.current_task_name or self.current_base_task_name or "未创建"
        template_name = self.template_combo.currentText() if self.template_combo.currentIndex() > 0 else "未选择"
        reference_name = os.path.basename(self.imported_file) if self.imported_file else "未导入"
        self.task_summary_label.setText(
            f"任务：{task_name}  |  模板：{template_name}  |  资料：{reference_name}"
        )
        
    def load_templates(self):
        self._template_content_cache.clear()
        try:
            self.template_combo.currentIndexChanged.disconnect(self._refresh_overview)
        except Exception:
            pass
        self.template_combo.blockSignals(True)
        self.template_combo.clear()
        self.template_combo.addItem("请选择模板...")
        template_folder = str(TEMPLATES_DIR)
        if os.path.exists(template_folder):
            files = os.listdir(template_folder)
            for file in files:
                if file.endswith(('.docx', '.doc')):
                    self.template_combo.addItem(file)
        self.template_combo.blockSignals(False)
        self.template_combo.currentIndexChanged.connect(self._refresh_overview)
        self._refresh_overview()
                    
    def import_file(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self, 
            "选择文件", 
            "", 
            "支持的文件 (*.docx *.doc *.txt *.pdf);;Word文档 (*.docx *.doc);;文本文件 (*.txt);;PDF文件 (*.pdf)"
        )
        if file_path:
            self.imported_file = file_path
            self._set_reference_label(file_path)
            
            content = FileHandler.read_file(file_path)
            if content:
                self.reference_material = content
                file_info = FileHandler.get_file_info(file_path)
                file_ext = os.path.splitext(file_path)[1].lower()
                if file_ext in ['.docx', '.doc']:
                    html_content = FileHandler.read_word_with_format(file_path)
                    if html_content:
                        self.preview_textedit.setHtml(self._optimize_html_for_preview(html_content))
                    else:
                        self.preview_textedit.setHtml(self._render_reference_preview(file_info, content))
                else:
                    self.preview_textedit.setHtml(self._render_reference_preview(file_info, content))
                self._set_preview_state("已载入参考材料", "info")
                self._refresh_overview()
                self.update_button_states()
            else:
                QMessageBox.warning(self, "警告", "文件读取失败！")
                self.imported_file = None
                self.reference_material = None
                self._set_reference_label(None)
                self._set_preview_placeholder()
                self._refresh_overview()
                self.update_button_states()
            
    def generate_document(self):
        project_name = self.project_name_input.text().strip()
        prompt = self.prompt_input.toPlainText()
        template = self.template_combo.currentText()

        if not project_name:
            QMessageBox.warning(self, "警告", "请填写项目名称！")
            self.project_name_input.setFocus()
            return

        if not prompt and not self.reference_material:
            QMessageBox.warning(self, "警告", "请输入补充需求说明或导入文件！")
            return

        if template == "请选择模板...":
            QMessageBox.warning(self, "警告", "请选择模板！")
            return

        # 读取模板文件内容
        template_content = self._read_template(template)
        if not template_content:
            QMessageBox.warning(self, "警告", f"模板文件 '{template}' 读取失败！")
            return

        if self.current_task_id and self.task_history and self.current_base_task_name:
            self.current_task_name = self._build_revision_task_name(
                self.current_base_task_name,
                len(self.task_history) + 1
            )
            self.update_task_status()

        self.is_generating = True
        self.btn_generate.setEnabled(False)
        self.is_first_chunk = True
        self._set_loading_preview()

        self.generate_thread = GenerateThread(
            self.get_ai_service(),
            prompt,
            self.reference_material,
            template,
            template_content,
            self.current_content
        )

        # 连接内容更新信号（流式输出）
        self.generate_thread.content_update.connect(self.on_content_update)
        self.generate_thread.finished.connect(self.on_generate_finished)
        self.generate_thread.start()

    def on_content_update(self, content):
        """实时更新预览内容（流式输出）"""
        try:
            # 如果是第一个内容块，清除加载提示
            if self.is_first_chunk and content.strip():
                self.is_first_chunk = False

            # 优化HTML以适配QTextEdit的显示
            preview_html = self._optimize_html_for_preview(content)
            self.preview_textedit.setHtml(preview_html)
            self._set_preview_state("实时输出中", "active")

            # 自动滚动到底部，跟随最新内容
            scrollbar = self.preview_textedit.verticalScrollBar()
            scrollbar.setValue(scrollbar.maximum())
        except Exception as e:
            print(f"更新预览失败: {e}")
        
    def _read_template(self, template_name):
        template_path = os.path.join(str(TEMPLATES_DIR), template_name)
        if os.path.exists(template_path):
            if os.path.splitext(template_path)[1].lower() in ['.docx', '.doc']:
                return FileHandler.read_word_with_format(template_path)
            return FileHandler.read_file(template_path)
        return None

    def _get_selected_template_path(self):
        if self.template_combo.currentIndex() <= 0:
            return None
        template_name = self.template_combo.currentText()
        template_path = os.path.join(str(TEMPLATES_DIR), template_name)
        return template_path if os.path.exists(template_path) else None

    def _ensure_template_tables(self, content):
        if self.template_combo.currentIndex() <= 0:
            return content
        template_content = self._read_template(self.template_combo.currentText())
        return FileHandler.ensure_template_tables(content, template_content)
        
    def on_generate_finished(self, result):
        self.is_generating = False
        self.update_button_states()

        if result.get("success"):
            content = result.get("content", "")
            content = self._ensure_template_tables(content)
            # 存储当前生成的内容
            self.current_content = content

            # 优化HTML以适配QTextEdit的显示
            preview_html = self._optimize_html_for_preview(content)

            # 使用QTextEdit显示生成的内容（支持HTML格式）
            self.preview_textedit.setHtml(preview_html)

            # 保存到历史记录
            self._save_to_history(content)

            # 更新任务状态
            self.update_task_status()
            self._set_preview_state("已生成，可导出", "success")

            QMessageBox.information(self, "成功", "文档生成成功！")
        elif result.get("success"):
            # 生成成功但被截断
            content = result.get("content", "")
            content = self._ensure_template_tables(content)
            self.current_content = content

            preview_html = self._optimize_html_for_preview(content)
            self.preview_textedit.setHtml(preview_html)

            self._save_to_history(content)
            self.update_task_status()
            self._set_preview_state("已生成（被截断），可导出", "warning")

            QMessageBox.warning(
                self, "警告",
                f"文档生成完成，但输出因达到 token 上限而被截断，文档可能不完整。\n\n"
                f"建议：\n1. 减少参考材料的篇幅\n2. 简化用户提示词\n3. 分多次生成不同章节"
            )
        else:
            error_msg = result.get("error", "未知错误")
            self.preview_textedit.setPlainText(f"生成失败: {error_msg}")
            self._set_preview_state("生成失败", "error")
            QMessageBox.critical(self, "错误", f"文档生成失败: {error_msg}")

    def _fix_tables_for_preview(self, soup):
        """预处理表格以兼容 QTextEdit（不支持 border-collapse、th、:first-child）。"""
        try:
            for table in soup.find_all('table'):
                table['width'] = '100%'
                table['cellspacing'] = table.get('cellspacing', '0')
                table['cellpadding'] = table.get('cellpadding', '0')
                existing_table_style = table.get('style', '')
                table_style_parts = existing_table_style.rstrip(';')
                if 'width' not in existing_table_style:
                    table_style_parts += '; width: 100%'
                if 'border-spacing' not in existing_table_style:
                    table_style_parts += '; border-spacing: 0'
                if 'margin-left' not in existing_table_style:
                    table_style_parts += '; margin-left: 0'
                if 'margin-right' not in existing_table_style:
                    table_style_parts += '; margin-right: 0'
                table['style'] = table_style_parts.strip('; ')
                # th → td + bold（QTextEdit 对 th 支持不稳定）
                for th in table.find_all('th'):
                    th.name = 'td'
                    existing_style = th.get('style', '')
                    if 'font-weight' not in existing_style:
                        th['style'] = (existing_style + '; font-weight: bold; text-align: center;').strip('; ')
                # 首行单元格加粗（模拟表头，QTextEdit 不支持 :first-child）
                rows = table.find_all('tr')
                if rows:
                    for cell in rows[0].find_all(['td', 'th']):
                        existing_style = cell.get('style', '')
                        if 'font-weight' not in existing_style:
                            cell['style'] = (existing_style + '; font-weight: bold;').strip('; ')
                # 强制设置边框以确保可见（QTextEdit border-spacing:0 需每格独立边框）
                for cell in table.find_all(['td', 'th']):
                    existing_style = cell.get('style', '')
                    if 'border' not in existing_style:
                        cell['style'] = (existing_style + '; border: 1px solid #999;').strip('; ')
                    if 'line-height' not in cell.get('style', ''):
                        cell['style'] = (cell.get('style', '') + '; line-height: 1.5;').strip('; ')
        except Exception:
            pass

    def _optimize_html_for_preview(self, html_content):
        """优化HTML以适配QTextEdit的预览显示"""
        palette = self._get_palette()
        bg = palette.get('card', '#ffffff')
        text_color = palette.get('text', '#1f2937')
        html_content = FileHandler.normalize_generated_content(html_content or "")
        if not html_content.strip().startswith('<'):
            # 纯文本，转换为HTML
            return f"<html><body style='background:{bg}; color:{text_color};'><div style='font-family: 宋体, SimSun, serif; line-height: 1.5; padding: 20px;'>{html_content.replace(chr(10), '<br>')}</div></body></html>"

        try:
            from bs4 import BeautifulSoup
            soup = BeautifulSoup(html_content, 'html.parser')

            # 处理所有p标签，将text-indent转换为更好的预览格式
            for p in soup.find_all('p'):
                if p.get('style'):
                    style = p.get('style')
                    # QTextEdit 对 ch 缩进支持不稳定，这里直接转成可见前缀
                    indent_match = re.search(r'text-indent:\s*([\d.]+)(ch|em)', style)
                    if indent_match:
                        indent_value = float(indent_match.group(1))
                        indent_unit = indent_match.group(2)
                        full_width_space_count = int(round(indent_value if indent_unit == 'ch' else indent_value / 2))
                        if full_width_space_count > 0:
                            indent_span = soup.new_tag('span')
                            indent_span['style'] = 'white-space: pre;'
                            indent_span.string = '\u3000' * full_width_space_count
                            p.insert(0, indent_span)

                        # 避免支持 text-indent 的渲染器出现双重缩进
                        p['style'] = re.sub(r'text-indent:\s*[\d.]+(?:ch|em)\s*;?', '', style).strip()

            # 表格预处理：增强 QTextEdit 兼容性
            self._fix_tables_for_preview(soup)

            # 包装完整的HTML结构
            html_wrapper = f"""
            <html>
            <head>
            <style>
                body {{
                    font-family: 宋体, SimSun, serif;
                    line-height: 1.5;
                    padding: 20px;
                    background-color: {bg};
                    color: {text_color};
                }}
                p {{
                    margin: 5px 0;
                }}
                center, center p {{
                    text-align: center;
                }}
                b, strong {{
                    font-weight: bold;
                }}
                table {{
                    border-spacing: 0;
                    width: 100%;
                    margin: 12px 0;
                    table-layout: fixed;
                }}
                td, th {{
                    border: 1px solid {text_color};
                    padding: 6px 8px;
                    vertical-align: top;
                    font-size: 12pt;
                    line-height: 1.5;
                }}
                th {{
                    background-color: {palette.get('accent_soft', '#e8f0ff')};
                    font-weight: bold;
                    text-align: center;
                }}
                .page-break {{
                    page-break-before: always;
                    height: 12px;
                    border-top: 1px dashed {palette.get('border', '#d1d5db')};
                    margin: 14px 0;
                }}
            </style>
            </head>
            <body>
            {str(soup)}
            </body>
            </html>
            """
            return html_wrapper
        except Exception as e:
            print(f"HTML优化失败: {e}")
            # 回退到原始内容
            return f"""
            <html>
            <head>
            <style>
                body {{
                    font-family: 宋体, SimSun, serif;
                    line-height: 1.5;
                    padding: 20px;
                    background-color: {bg};
                    color: {text_color};
                }}
            </style>
            </head>
            <body>
            {html_content}
            </body>
            </html>
            """
        
    def close_task(self):
        project_name = self.project_name_input.text().strip()
        if self.current_content and not project_name:
            QMessageBox.warning(self, "警告", "请先填写项目名称，再保存任务！")
            self.project_name_input.setFocus()
            return

        # 如果有生成的内容但任务名称还是默认值，用项目名称更新历史记录中的任务名
        if self.current_content and project_name and self.current_task_id:
            self._update_history_task_name(project_name)

        saved_name = project_name or "未命名任务"
        # 清空当前界面状态
        self.project_name_input.clear()
        self.prompt_input.clear()
        self.imported_file = None
        self._set_reference_label(None)
        self.reference_material = None
        self.current_content = None
        self.current_task_id = None
        self.current_task_name = None
        self.current_base_task_name = None
        self.task_history = []
        self.template_combo.setCurrentIndex(0)
        self._set_preview_placeholder()

        # 自动创建新任务，让用户可以继续操作
        self.current_task_id = f"task_{int(datetime.now().timestamp())}"
        self.current_task_name = "未命名任务"
        self.current_base_task_name = "未命名任务"
        self.update_task_status()
        self._refresh_overview()
        QMessageBox.information(self, "成功", f"任务「{saved_name}」已保存！可以继续创建新任务。")
    
    def export_to_word(self):
        # 导出当前内容为Word文档
        if not self.current_content:
            QMessageBox.warning(self, "警告", "没有可导出的内容！")
            return
        
        # 使用任务名称作为默认文件名
        if self.current_task_name:
            default_name = f"{self.current_task_name}.docx"
        else:
            default_name = f"文档_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
        
        file_path, _ = QFileDialog.getSaveFileName(
            self, 
            "保存Word文档", 
            default_name, 
            "Word文档 (*.docx)"
        )
        
        if file_path:
            # 使用FileHandler导出Word
            if FileHandler.export_to_word(self.current_content, file_path, self._get_selected_template_path()):
                QMessageBox.information(self, "成功", f"文档已成功导出到：{file_path}")
            else:
                QMessageBox.critical(self, "错误", "导出Word文档失败！")
    
    def create_task(self):
        # 如果当前任务有内容，先确认是否保存
        if self.current_content:
            project_name = self.project_name_input.text().strip()
            if not project_name:
                reply = QMessageBox.question(
                    self, "确认", "当前任务有未保存的内容，但未填写项目名称。\n继续将丢失当前任务数据，是否继续？",
                    QMessageBox.Yes | QMessageBox.No, QMessageBox.No
                )
                if reply != QMessageBox.Yes:
                    return
            else:
                reply = QMessageBox.question(
                    self, "确认", f"是否先保存当前任务「{project_name}」？",
                    QMessageBox.Yes | QMessageBox.No | QMessageBox.Cancel, QMessageBox.Yes
                )
                if reply == QMessageBox.Cancel:
                    return
                if reply == QMessageBox.Yes:
                    self._update_history_task_name(project_name)

        # 创建新任务
        self.project_name_input.clear()
        self.prompt_input.clear()
        self.imported_file = None
        self._set_reference_label(None)
        self.reference_material = None
        self.current_content = None
        self.current_task_id = f"task_{int(datetime.now().timestamp())}"
        self.current_task_name = "未命名任务"
        self.current_base_task_name = "未命名任务"
        self.task_history = []
        self.template_combo.setCurrentIndex(0)
        self._set_preview_placeholder()
        self.update_task_status()
        self._refresh_overview()
        self.project_name_input.setFocus()
    
    def update_task_status(self):
        # 更新任务状态显示
        if not self.current_task_id:
            self.task_status_display.setText("待创建任务")
            if self.theme_manager:
                self.task_status_display.setStyleSheet(self.theme_manager.get_status_badge_style("default"))
        else:
            operation_count = len(self.task_history)
            task_info = self.current_task_name if self.current_task_name else "未命名任务"
            self.task_status_display.setText(f"进行中 · {task_info} · {operation_count} 次操作")
            if self.theme_manager:
                self.task_status_display.setStyleSheet(self.theme_manager.get_status_badge_style("active"))

        self._refresh_overview()
        self.update_button_states()
    
    def _on_project_name_changed(self, text):
        name = text.strip()
        if name:
            self.current_base_task_name = name
            self.current_task_name = name
            self._refresh_overview()
            self.update_task_status()

    def _get_template_content(self, template_name):
        if template_name in self._template_content_cache:
            return self._template_content_cache[template_name]
        content = self._read_template(template_name)
        if content:
            self._template_content_cache[template_name] = content
        return content

    def update_button_states(self):
        # 更新按钮的启用/禁用状态
        if not self.current_task_id:
            # 未开始状态
            self.btn_generate.setEnabled(False)
            self.btn_close_task.setEnabled(False)
            self.btn_export.setEnabled(False)
        else:
            # 进行中状态
            has_template = self.template_combo.currentIndex() > 0
            has_prompt = self.prompt_input.toPlainText().strip() != ""
            has_reference = bool(self.reference_material)
            self.btn_generate.setEnabled(has_template and (has_prompt or has_reference))
            self.btn_close_task.setEnabled(True)
            # 如果有生成的内容，启用导出按钮
            self.btn_export.setEnabled(bool(self.current_content))
    
    def update_button_states(self):
        has_template = self.template_combo.currentIndex() > 0
        has_project = self.project_name_input.text().strip() != ""
        has_prompt = self.prompt_input.toPlainText().strip() != ""
        has_reference = bool(self.reference_material)
        has_detail = has_prompt or has_reference
        has_action = has_detail or bool(self.current_content)

        if not self.current_task_id:
            self.template_combo.setEnabled(False)
            self.project_name_input.setEnabled(False)
            self.prompt_input.setEnabled(False)
            self.btn_import.setEnabled(False)
            self.btn_generate.setEnabled(False)
            self.btn_close_task.setEnabled(False)
            self.btn_export.setEnabled(False)
            self._update_step_states(False, False, False)
            return

        self.template_combo.setEnabled(True)
        self.project_name_input.setEnabled(has_template)
        self.prompt_input.setEnabled(has_template and has_project)
        self.btn_import.setEnabled(has_template and has_project)
        self.btn_generate.setEnabled((not self.is_generating) and has_template and has_project and has_detail)
        self.btn_close_task.setEnabled(True)
        self.btn_export.setEnabled(bool(self.current_content))
        self._update_step_states(
            has_template,
            has_template and has_project,
            has_template and has_project and has_action,
        )

    def load_history_data(self, history_data):
        # 加载历史记录数据到主页
        if 'task_id' in history_data:
            # 新的数据结构
            self.current_task_id = history_data.get('task_id')
            self.current_base_task_name = history_data.get('task_name', '未命名任务')
            self.project_name_input.setText(self.current_base_task_name)
            reference_file = history_data.get('reference_file', '无')
            self.imported_file = reference_file if reference_file and reference_file != '无' else None
            self.reference_material = None
            self._set_reference_label(self.imported_file)
            template = history_data.get('template', '')
            operations = history_data.get('operations', [])
            self.task_history = operations  # 加载任务历史
            self.current_task_name = self._build_revision_task_name(
                self.current_base_task_name,
                len(operations) + 1
            ) if operations else self.current_base_task_name
            
            # 设置模板
            for i in range(self.template_combo.count()):
                if self.template_combo.itemText(i) == template:
                    self.template_combo.setCurrentIndex(i)
                    break
            
            # 加载最后一次操作的内容
            if operations:
                last_operation = operations[-1]
                self.current_content = self._ensure_template_tables(last_operation.get('content', ''))
                self.prompt_input.setPlainText(last_operation.get('prompt', ''))
                # 优化HTML以适配QTextEdit的显示
                preview_html = self._optimize_html_for_preview(self.current_content)
                self.preview_textedit.setHtml(preview_html)
                # 更新任务状态
                self.update_task_status()
                self._set_preview_state("已加载历史版本", "info")
                # 显示提示
                QMessageBox.information(self, "成功", f"已加载历史任务，包含 {len(operations)} 次操作。可以继续修订！")
        else:
            # 旧的数据结构
            template = history_data.get('template', '')
            content = history_data.get('content', '')
            reference_file = history_data.get('reference_file', '无')
            
            # 创建新的任务ID
            self.current_task_id = f"task_{int(datetime.now().timestamp())}"
            self.current_base_task_name = history_data.get('task_name', '未命名任务')
            self.project_name_input.setText(self.current_base_task_name)
            self.imported_file = reference_file if reference_file and reference_file != '无' else None
            self.reference_material = None
            self._set_reference_label(self.imported_file)
            # 创建操作记录
            operation = {
                'timestamp': history_data.get('timestamp', datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
                'prompt': history_data.get('prompt', ''),
                'content': content
            }
            self.task_history = [operation]  # 加载任务历史
            self.current_task_name = self._build_revision_task_name(
                self.current_base_task_name,
                len(self.task_history) + 1
            )
            self.prompt_input.setPlainText(history_data.get('prompt', ''))
            
            # 设置模板
            for i in range(self.template_combo.count()):
                if self.template_combo.itemText(i) == template:
                    self.template_combo.setCurrentIndex(i)
                    break
            
            # 加载内容
            self.current_content = self._ensure_template_tables(content)
            # 优化HTML以适配QTextEdit的显示
            preview_html = self._optimize_html_for_preview(self.current_content)
            self.preview_textedit.setHtml(preview_html)
            # 更新任务状态
            self.update_task_status()
            self._set_preview_state("已加载历史版本", "info")
            # 显示提示
            QMessageBox.information(self, "成功", "已加载历史记录，可以继续修订！")
        
    def _save_to_history(self, content):
        prompt = self.prompt_input.toPlainText()
        template = self.template_combo.currentText()
        reference_file = self.imported_file
        
        if template != "请选择模板..." and (prompt or self.reference_material):
            try:
                history_file = str(HISTORY_FILE)
                history = []
                
                if os.path.exists(history_file):
                    with open(history_file, 'r', encoding='utf-8') as f:
                        history = json.load(f)
                
                timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                
                # 创建操作记录
                operation = {
                    'timestamp': timestamp,
                    'prompt': prompt,
                    'content': content
                }
                
                # 如果当前有任务ID，更新现有任务
                if self.current_task_id:
                    task_updated = False
                    for task in history:
                        if task.get('task_id') == self.current_task_id:
                            task['operations'].append(operation)
                            self.task_history.append(operation)
                            task['last_updated'] = timestamp
                            task_updated = True
                            break
                    
                    if not task_updated:
                        # 如果任务ID不存在，创建新任务
                        self.current_task_id = f"task_{int(datetime.now().timestamp())}"
                        self.task_history = [operation]
                        task_data = {
                            'task_id': self.current_task_id,
                            'task_name': self.current_base_task_name or self.current_task_name or '未命名任务',
                            'created_at': timestamp,
                            'last_updated': timestamp,
                            'template': template,
                            'reference_file': reference_file or '无',
                            'operations': self.task_history
                        }
                        history.insert(0, task_data)
                else:
                    # 第一次生成，创建新任务
                    self.current_task_id = f"task_{int(datetime.now().timestamp())}"
                    self.task_history = [operation]
                    task_data = {
                        'task_id': self.current_task_id,
                        'task_name': self.current_base_task_name or self.current_task_name or '未命名任务',
                        'created_at': timestamp,
                        'last_updated': timestamp,
                        'template': template,
                        'reference_file': reference_file or '无',
                        'operations': self.task_history
                    }
                    history.insert(0, task_data)
                
                os.makedirs(os.path.dirname(history_file), exist_ok=True)
                with open(history_file, 'w', encoding='utf-8') as f:
                    json.dump(history, f, ensure_ascii=False, indent=2)
                    
            except Exception as e:
                print(f"保存历史记录失败: {e}")

    def _update_history_task_name(self, new_name):
        """更新历史记录中当前任务的名称"""
        try:
            history_file = str(HISTORY_FILE)
            if not os.path.exists(history_file):
                return
            with open(history_file, 'r', encoding='utf-8') as f:
                history = json.load(f)
            for task in history:
                if task.get('task_id') == self.current_task_id:
                    task['task_name'] = new_name
                    break
            os.makedirs(os.path.dirname(history_file), exist_ok=True)
            with open(history_file, 'w', encoding='utf-8') as f:
                json.dump(history, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"更新任务名称失败: {e}")

    def _build_revision_task_name(self, base_name, revision_number):
        clean_base_name = (base_name or "未命名任务").strip()
        clean_base_name = re.sub(r'第\d+次修订$', '', clean_base_name).strip()
        return f"{clean_base_name}第{revision_number}次修订"
    
    def apply_theme(self):
        # 应用主题到主页
        if self.theme_manager:
            if hasattr(self, 'btn_create_task'):
                self.btn_create_task.setStyleSheet(self.theme_manager.get_colored_button_style('secondary'))
            if hasattr(self, 'btn_close_task'):
                self.btn_close_task.setStyleSheet(self.theme_manager.get_colored_button_style('success'))
            if hasattr(self, 'btn_generate'):
                self.btn_generate.setStyleSheet(self.theme_manager.get_colored_button_style('primary'))
            if hasattr(self, 'btn_export'):
                self.btn_export.setStyleSheet(self.theme_manager.get_colored_button_style('info'))
            if hasattr(self, 'btn_import'):
                self.btn_import.setStyleSheet(self.theme_manager.get_button_style(active=False))

            if hasattr(self, 'prompt_input'):
                self.prompt_input.setStyleSheet(self.theme_manager.get_textedit_style())
            if hasattr(self, 'file_path_label'):
                self.file_path_label.setStyleSheet(self.theme_manager.get_label_card_style())
            if hasattr(self, 'template_combo'):
                self.template_combo.setStyleSheet(self.theme_manager.get_combobox_style())
            if hasattr(self, 'preview_textedit'):
                self.preview_textedit.setStyleSheet(self.theme_manager.get_preview_style())

            self.update_task_status()
            self._set_preview_state(self.preview_status_label.text(), self.preview_state_tone)
            if self.current_content:
                self.preview_textedit.setHtml(self._optimize_html_for_preview(self.current_content))
            elif self.reference_material and self.imported_file:
                file_info = FileHandler.get_file_info(self.imported_file)
                self.preview_textedit.setHtml(self._render_reference_preview(file_info, self.reference_material))
            else:
                self._set_preview_placeholder()
    
