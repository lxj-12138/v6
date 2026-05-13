import os
import html
import zipfile
from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.text import WD_COLOR_INDEX
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml.table import CT_Tbl
from docx.oxml.text.paragraph import CT_P
from docx.table import Table
from docx.text.paragraph import Paragraph
from PyPDF2 import PdfReader
import re
from lxml import etree
from bs4 import BeautifulSoup, NavigableString

class FileHandler:
    PLACEHOLDER_HIGHLIGHT_STYLE = "background-color: #fff2cc"
    PLACEHOLDER_KEYWORDS = (
        "待补充", "需补充", "需要补充", "待确认", "需确认", "需要确认",
        "待明确", "需明确", "需要明确", "待填写", "请补充", "待定",
        "根据实际", "根据项目", "根据需求", "按实际", "设计确认后填写"
    )
    PLACEHOLDER_PATTERN = re.compile(
        r'(\[[^\[\]]*(?:(?:待|需|需要|请)[^\[\]]*(?:补充|确认|明确|填写|确定)|(?:根据|按|由)[^\[\]]*(?:实际|项目|需求|要求|设计)[^\[\]]*(?:填写|补充|确认|明确|确定))[^\[\]]*\]'
        r'|【[^】]*(?:(?:待|需|需要|请)[^】]*(?:补充|确认|明确|填写|确定)|(?:根据|按|由)[^】]*(?:实际|项目|需求|要求|设计)[^】]*(?:填写|补充|确认|明确|确定))[^】]*】'
        r'|（[^）]*(?:(?:待|需|需要|请)[^）]*(?:补充|确认|明确|填写|确定)|(?:根据|按|由)[^）]*(?:实际|项目|需求|要求|设计)[^）]*(?:填写|补充|确认|明确|确定))[^）]*）'
        r'|(?:待补充|需补充|需要补充|待确认|需确认|需要确认|待明确|需明确|需要明确|待填写|请补充|待定|根据实际项目要求填写|待设计确认后填写|根据项目需求补充|根据项目特殊要求补充))'
    )

    @staticmethod
    def read_file(file_path):
        if not os.path.exists(file_path):
            return None
            
        file_ext = os.path.splitext(file_path)[1].lower()
        
        try:
            if file_ext in ['.docx', '.doc']:
                return FileHandler._read_word(file_path)
            elif file_ext == '.pdf':
                return FileHandler._read_pdf(file_path)
            elif file_ext == '.txt':
                return FileHandler._read_text(file_path)
            else:
                return None
        except Exception as e:
            print(f"读取文件失败: {e}")
            return None
            
    @staticmethod
    def _read_word(file_path):
        try:
            doc = Document(file_path)
            raw_table_grids = FileHandler._extract_raw_table_vmerge(file_path)
            content = []
            table_idx = 0
            for block in FileHandler._iter_document_blocks(doc):
                if isinstance(block, Paragraph):
                    paragraph_text = block.text.strip()
                    if paragraph_text:
                        content.append(paragraph_text)
                elif isinstance(block, Table):
                    raw_grid = raw_table_grids[table_idx] if table_idx < len(raw_table_grids) else None
                    table_text = FileHandler._table_to_text(block, raw_grid=raw_grid)
                    table_idx += 1
                    if table_text:
                        content.append(table_text)
            return '\n\n'.join(content)
        except Exception as e:
            print(f"读取Word文件失败: {e}")
            return None
            
    @staticmethod
    def _extract_raw_table_vmerge(docx_path):
        """从原始 XML 提取每个表格单元格的 vMerge 状态，绕过 python-docx 归一化。
        返回: [[[{'colspan': int, 'v_merge': str|None}, ...], ...], ...]
        """
        try:
            with zipfile.ZipFile(docx_path) as z:
                xml = z.read('word/document.xml')
            root = etree.fromstring(xml)
            ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

            tables_grids = []
            for tbl in root.iter(f'{{{ns}}}tbl'):
                rows_data = []
                for tr in tbl:
                    if tr.tag != f'{{{ns}}}tr':
                        continue
                    cells = []
                    for tc in tr:
                        if tc.tag != f'{{{ns}}}tc':
                            continue
                        tcPr = tc.find(f'{{{ns}}}tcPr')
                        colspan = 1
                        v_merge = None
                        if tcPr is not None:
                            gs = tcPr.find(f'{{{ns}}}gridSpan')
                            if gs is not None:
                                colspan = int(gs.get(f'{{{ns}}}val', 1))
                            vm = tcPr.find(f'{{{ns}}}vMerge')
                            if vm is not None:
                                vm_val = vm.get(f'{{{ns}}}val')
                                v_merge = 'restart' if vm_val == 'restart' else 'continue'
                        cells.append({'colspan': colspan, 'v_merge': v_merge})
                    if cells:
                        rows_data.append(cells)
                if rows_data:
                    tables_grids.append(rows_data)
            return tables_grids
        except Exception:
            return []

    @staticmethod
    def read_word_with_format(file_path):
        try:
            doc = Document(file_path)
            raw_table_grids = FileHandler._extract_raw_table_vmerge(file_path)
            html_content = []
            html_content.append('<html><head><style>')
            html_content.append('body { font-family: SimSun, serif; line-height: 1.5; }')
            html_content.append('p { margin: 10px 0; }')
            html_content.append('b { font-weight: bold; }')
            html_content.append('i { font-style: italic; }')
            html_content.append('u { text-decoration: underline; }')
            html_content.append('table { border-collapse: collapse; width: 100%; margin: 12px 0; }')
            html_content.append('td, th { border: 1px solid black; padding: 6px; vertical-align: top; }')
            html_content.append('</style></head><body>')

            table_idx = 0
            for block in FileHandler._iter_document_blocks(doc):
                if isinstance(block, Paragraph):
                    paragraph_html = FileHandler._word_paragraph_to_html(block)
                    if paragraph_html:
                        html_content.append(paragraph_html)
                elif isinstance(block, Table):
                    raw_grid = raw_table_grids[table_idx] if table_idx < len(raw_table_grids) else None
                    table_html = FileHandler._word_table_to_html(block, raw_grid=raw_grid)
                    table_idx += 1
                    if table_html:
                        html_content.append(table_html)

            html_content.append('</body></html>')
            return ''.join(html_content)
        except Exception as e:
            print(f"读取Word文件格式失败: {e}")
            return None
            
    @staticmethod
    def _read_pdf(file_path):
        try:
            reader = PdfReader(file_path)
            content = []
            for page in reader.pages:
                text = page.extract_text()
                if text.strip():
                    content.append(text)
            return '\n'.join(content)
        except Exception as e:
            print(f"读取PDF文件失败: {e}")
            return None
            
    @staticmethod
    def _read_text(file_path):
        try:
            with open(file_path, 'r', encoding='utf-8') as f:
                return f.read()
        except UnicodeDecodeError:
            try:
                with open(file_path, 'r', encoding='gbk') as f:
                    return f.read()
            except Exception as e:
                print(f"读取文本文件失败: {e}")
                return None
        except Exception as e:
            print(f"读取文本文件失败: {e}")
            return None
            
    @staticmethod
    def get_file_info(file_path):
        if not os.path.exists(file_path):
            return None
            
        file_ext = os.path.splitext(file_path)[1].lower()
        file_name = os.path.basename(file_path)
        file_size = os.path.getsize(file_path)
        
        return {
            'name': file_name,
            'path': file_path,
            'extension': file_ext,
            'size': file_size,
            'size_mb': round(file_size / (1024 * 1024), 2)
        }

    @staticmethod
    def _iter_document_blocks(doc):
        """按文档实际顺序遍历段落和表格。"""
        for child in doc.element.body.iterchildren():
            if isinstance(child, CT_P):
                yield Paragraph(child, doc)
            elif isinstance(child, CT_Tbl):
                yield Table(child, doc)

    @staticmethod
    def _table_to_text(table, raw_grid=None):
        """将 Word 表格转为文本，合并单元格以 [合并N列] / [合并N行] 标记。

        raw_grid: 从原始 XML 提取的 vMerge 状态，绕过 python-docx 归一化。
        """
        num_rows = len(table.rows)
        if num_rows == 0:
            return ""

        # 收集每个单元格的文本、colspan、vMerge 信息
        row_data = []
        max_cols = 0
        for r, row in enumerate(table.rows):
            cells_info = []
            seen_tc_ids = set()
            raw_cells = raw_grid[r] if raw_grid and r < len(raw_grid) else None
            raw_idx = 0
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_tc_ids:
                    continue  # 合并单元格在 row.cells 中重复出现，跳过
                seen_tc_ids.add(tc_id)

                tcPr = cell._tc.tcPr
                colspan = 1
                v_merge_val = None
                if raw_cells and raw_idx < len(raw_cells):
                    raw_cell = raw_cells[raw_idx]
                    colspan = raw_cell.get('colspan', 1)
                    v_merge_val = raw_cell.get('v_merge')
                elif tcPr is not None:
                    gs = tcPr.grid_span
                    if gs is not None and gs > 1:
                        colspan = gs  # grid_span 直接返回 int
                    vm = tcPr.vMerge
                    if vm is not None:
                        v_merge_val = vm.val
                raw_idx += 1

                cell_parts = [p.text.strip() for p in cell.paragraphs if p.text.strip()]
                cell_text = ' '.join(cell_parts).strip()
                cell_text = re.sub(r'\s+', ' ', cell_text)
                cells_info.append({
                    'text': cell_text if cell_text else ' ',
                    'colspan': colspan,
                    'v_merge': v_merge_val,
                    'is_restart': (v_merge_val == 'restart'),
                })
            row_data.append(cells_info)
            total_span = sum(c['colspan'] for c in cells_info)
            max_cols = max(max_cols, total_span)

        if max_cols == 0:
            return ""

        # 构建网格
        grid = [[None] * max_cols for _ in range(num_rows)]
        for r, cells_info in enumerate(row_data):
            col = 0
            for ci in cells_info:
                while col < max_cols and grid[r][col] is not None:
                    col += 1
                if col >= max_cols:
                    break

                if ci['v_merge'] is not None and not ci['is_restart']:
                    for rr in range(r - 1, -1, -1):
                        if grid[rr][col] is not None and grid[rr][col].get('is_restart'):
                            grid[rr][col]['rowspan'] += 1
                            break
                    for cc in range(col, col + ci['colspan']):
                        if cc < max_cols:
                            grid[r][cc] = {'covered': True}
                    col += ci['colspan']
                    continue

                ci['rowspan'] = 1
                for cc in range(col, col + ci['colspan']):
                    if cc < max_cols:
                        grid[r][cc] = ci
                col += ci['colspan']

        # 生成文本
        rows = []
        for r in range(num_rows):
            cell_texts = []
            col = 0
            while col < max_cols:
                cell_info = grid[r][col]
                if cell_info is None:
                    cell_texts.append(' ')
                    col += 1
                    continue
                if cell_info.get('covered'):
                    col += 1
                    continue

                text = cell_info['text']
                colspan = cell_info['colspan']
                rowspan = cell_info.get('rowspan', 1)
                prefix = []
                if colspan > 1:
                    prefix.append(f"合并{colspan}列")
                if rowspan > 1:
                    prefix.append(f"合并{rowspan}行")
                if prefix:
                    text = f"[{'，'.join(prefix)}] {text}"
                cell_texts.append(text)
                col += colspan

            if cell_texts:
                rows.append(cell_texts)

        if not rows:
            return ""

        lines = ["[表格]"]
        for row in rows:
            lines.append(" | ".join(row))
        lines.append("[/表格]")
        return "\n".join(lines)

    @staticmethod
    def _word_run_to_html(run):
        text = html.escape(run.text or "").replace('\n', '<br>')
        has_page_break = FileHandler._run_has_page_break(run)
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
            text += FileHandler._page_break_html()
        return text

    @staticmethod
    def _get_paragraph_heading_level(paragraph):
        """检测 Word 段落的大纲级别，返回 1-6 的整数或 None。"""
        try:
            # 方法1：通过样式名判断（英文 Heading 1/2/3... 或中文 标题 1/2/3...）
            style_name = paragraph.style.name
            if style_name:
                style_name = style_name.strip()
                if style_name.startswith('Heading '):
                    level = int(style_name.split(' ', 1)[1])
                    return min(level, 6) if 1 <= level <= 9 else None
                if style_name.startswith('标题 '):
                    level = int(style_name.split(' ', 1)[1])
                    return min(level, 6) if 1 <= level <= 9 else None

            # 方法2：通过 XML 的 outlineLvl 判断
            pPr = paragraph._element.find(qn('w:pPr'))
            if pPr is not None:
                outline = pPr.find(qn('w:outlineLvl'))
                if outline is not None:
                    val = outline.get(qn('w:val'))
                    if val is not None:
                        level = int(val) + 1
                        return min(level, 6) if 1 <= level <= 9 else None
        except Exception:
            pass
        return None

    @staticmethod
    def _get_first_line_indent_chars(paragraph):
        """读取 Word 段落首行缩进，并换算成 HTML 的 ch 单位。"""
        try:
            p_pr = paragraph._element.find(qn('w:pPr'))
            if p_pr is not None:
                ind = p_pr.find(qn('w:ind'))
                if ind is not None:
                    first_line_chars = ind.get(qn('w:firstLineChars'))
                    if first_line_chars:
                        value = int(first_line_chars) / 100
                        return value if value > 0 else None

                    first_line = ind.get(qn('w:firstLine'))
                    if first_line:
                        first_line_pt = int(first_line) / 20
                        font_size_pt = FileHandler._paragraph_font_size_pt(paragraph)
                        value = first_line_pt / font_size_pt
                        return value if value > 0 else None

            indent = paragraph.paragraph_format.first_line_indent
            if indent is None and paragraph.style is not None:
                indent = paragraph.style.paragraph_format.first_line_indent
            if indent is not None and indent.pt > 0:
                value = indent.pt / FileHandler._paragraph_font_size_pt(paragraph)
                return value if value > 0 else None
        except Exception:
            pass
        return None

    @staticmethod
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

    @staticmethod
    def _word_paragraph_to_html(paragraph):
        paragraph_has_page_break = FileHandler._paragraph_has_page_break(paragraph)
        if not paragraph.text.strip() and not paragraph_has_page_break:
            return ""

        styles = []
        prefix_html = FileHandler._page_break_html() if FileHandler._paragraph_has_page_break_before(paragraph) else ""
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
        first_line_indent = FileHandler._get_first_line_indent_chars(paragraph)
        if first_line_indent:
            styles.append(f"text-indent: {first_line_indent:g}ch")

        first_run = next((run for run in paragraph.runs if run.text.strip()), None)
        if first_run:
            if first_run.font.name:
                styles.append(f"font-family: {first_run.font.name}")
            if first_run.font.size:
                styles.append(f"font-size: {first_run.font.size.pt:g}pt")

        inner_html = ''.join(
            FileHandler._word_run_to_html(run)
            for run in paragraph.runs
            if run.text
        )
        if not inner_html:
            inner_html = html.escape(paragraph.text).replace('\n', '<br>')
        if not paragraph.text.strip() and paragraph_has_page_break:
            return prefix_html or FileHandler._page_break_html()

        style_attr = f" style=\"{'; '.join(styles)}\"" if styles else ""
        heading_level = FileHandler._get_paragraph_heading_level(paragraph)
        if heading_level:
            tag = f"h{heading_level}"
            return f"{prefix_html}<{tag}{style_attr}>{inner_html}</{tag}>"
        return f"{prefix_html}<p{style_attr}>{inner_html}</p>"

    @staticmethod
    def _page_break_html():
        return '<div class="page-break" style="page-break-before: always;"></div>'

    @staticmethod
    def _run_has_page_break(run):
        try:
            return any(
                br.get(qn('w:type')) == 'page'
                for br in run._element.iter(qn('w:br'))
            )
        except Exception:
            return False

    @staticmethod
    def _paragraph_has_page_break(paragraph):
        return any(FileHandler._run_has_page_break(run) for run in paragraph.runs)

    @staticmethod
    def _paragraph_has_page_break_before(paragraph):
        try:
            p_pr = paragraph._element.pPr
            return p_pr is not None and p_pr.find(qn('w:pageBreakBefore')) is not None
        except Exception:
            return False

    @staticmethod
    def _word_table_to_html(table, raw_grid=None):
        """将 Word 表格转为 HTML，检测并保留合并单元格（colspan/rowspan）。

        raw_grid: 从原始 XML 提取的 vMerge 状态，格式为
            [[{'colspan': int, 'v_merge': str|None}, ...], ...]
            用于绕过 python-docx 对 vMerge 的归一化。
        """
        num_rows = len(table.rows)
        if num_rows == 0:
            return ""

        # 第一遍：读取单元格属性，跳过合并产生的重复 _tc
        # 如果提供了 raw_grid，优先使用其中的 v_merge / colspan
        row_data = []
        max_cols = 0
        for r, row in enumerate(table.rows):
            cells_info = []
            seen_tc_ids = set()
            raw_cells = raw_grid[r] if raw_grid and r < len(raw_grid) else None
            raw_idx = 0
            for cell in row.cells:
                tc_id = id(cell._tc)
                if tc_id in seen_tc_ids:
                    continue  # 合并单元格在 row.cells 中重复出现，跳过
                seen_tc_ids.add(tc_id)

                tcPr = cell._tc.tcPr
                colspan = 1
                v_merge_val = None

                # 从 raw_grid 获取正确的 vMerge（优先）
                if raw_cells and raw_idx < len(raw_cells):
                    raw_cell = raw_cells[raw_idx]
                    colspan = raw_cell.get('colspan', 1)
                    v_merge_val = raw_cell.get('v_merge')
                else:
                    if tcPr is not None:
                        gs = tcPr.grid_span
                        if gs is not None and gs > 1:
                            colspan = gs  # grid_span 直接返回 int
                        vm = tcPr.vMerge
                        if vm is not None:
                            v_merge_val = vm.val  # 可能被归一化，不可靠

                raw_idx += 1
                cells_info.append({
                    'cell': cell,
                    'colspan': colspan,
                    'v_merge': v_merge_val,
                    'is_restart': (v_merge_val == 'restart'),
                })
            row_data.append(cells_info)
            total_span = sum(c['colspan'] for c in cells_info)
            max_cols = max(max_cols, total_span)

        if max_cols == 0:
            return ""

        # 第二遍：构建网格并计算 rowspan
        grid = [[None] * max_cols for _ in range(num_rows)]
        for r, cells_info in enumerate(row_data):
            col = 0
            for ci in cells_info:
                while col < max_cols and grid[r][col] is not None:
                    col += 1
                if col >= max_cols:
                    break

                if ci['v_merge'] is not None and not ci['is_restart']:
                    # vMerge 延续单元格 — 找到上方 restart 单元格，增加其 rowspan
                    for rr in range(r - 1, -1, -1):
                        if grid[rr][col] is not None and grid[rr][col].get('is_restart'):
                            grid[rr][col]['rowspan'] += 1
                            break
                    for cc in range(col, col + ci['colspan']):
                        if cc < max_cols:
                            grid[r][cc] = {'covered': True}
                    col += ci['colspan']
                    continue

                ci['rowspan'] = 1
                for cc in range(col, col + ci['colspan']):
                    if cc < max_cols:
                        grid[r][cc] = ci
                col += ci['colspan']

        # 第三遍：生成 HTML
        rows_html = []
        for r in range(num_rows):
            cell_html_list = []
            col = 0
            while col < max_cols:
                cell_info = grid[r][col]
                if cell_info is None:
                    cell_html_list.append(
                        '<td style="border: 1px solid black; padding: 6px; vertical-align: top;">'
                        '<p></p></td>'
                    )
                    col += 1
                    continue
                if cell_info.get('covered'):
                    col += 1
                    continue

                cell = cell_info['cell']
                colspan = cell_info['colspan']
                rowspan = cell_info.get('rowspan', 1)

                paragraphs_html = []
                for paragraph in cell.paragraphs:
                    paragraph_html = FileHandler._word_paragraph_to_html(paragraph)
                    if paragraph_html:
                        paragraphs_html.append(paragraph_html)
                if not paragraphs_html:
                    fallback = html.escape(cell.text.strip())
                    paragraphs_html.append(
                        f"<p>{fallback}</p>" if fallback else "<p></p>"
                    )

                attrs = 'style="border: 1px solid black; padding: 6px; vertical-align: top;"'
                if colspan > 1:
                    attrs += f' colspan="{colspan}"'
                if rowspan > 1:
                    attrs += f' rowspan="{rowspan}"'

                cell_html_list.append(
                    f"<td {attrs}>{''.join(paragraphs_html)}</td>"
                )
                col += colspan

            if cell_html_list:
                row_style = ""
                try:
                    if table.rows[r].height:
                        row_style = f' style="height: {table.rows[r].height.pt:g}pt;"'
                except Exception:
                    row_style = ""
                rows_html.append(f"<tr{row_style}>" + ''.join(cell_html_list) + "</tr>")

        if not rows_html:
            return ""

        return (
            "<table width=\"100%\" cellspacing=\"0\" cellpadding=\"0\" "
            "style=\"border-collapse: collapse; border-spacing: 0; width: 100%; font-size: 12pt;\">"
            + ''.join(rows_html)
            + "</table>"
        )
    
    @staticmethod
    def export_to_word(content, file_path, template_path=None):
        """导出内容到Word文档，支持HTML格式"""
        try:
            # 加载模板或创建空白文档
            has_toc = False
            if template_path and os.path.exists(template_path):
                try:
                    doc = Document(template_path)

                    # 检测模板是否有 TOC
                    has_toc = FileHandler._document_has_toc(doc)

                    # 找到模板目录所在的 body 元素并保留前面的内容（封面页等）
                    body = doc.element.body
                    sect_pr = body.sectPr
                    toc_element = None
                    ns = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'

                    for child in body:
                        for instr in child.iter(f'{{{ns}}}instrText'):
                            if instr.text and re.search(r'\bTOC\b', instr.text, re.IGNORECASE):
                                toc_element = child
                                break
                        if toc_element is not None:
                            break

                    if toc_element is not None:
                        has_toc = True
                        # 找到 TOC 所在元素在 body 中的索引
                        children = list(body)
                        toc_idx = children.index(toc_element)

                        # 保留模板目录元素本身，删除目录之后的旧正文（除 sectPr）
                        for child in children:
                            child_idx = children.index(child)
                            if child_idx > toc_idx and child is not sect_pr:
                                body.remove(child)
                    else:
                        # 没有 TOC，清空整个 body
                        FileHandler._clear_document_body(doc)

                    if sect_pr is not None and sect_pr.getparent() is None:
                        body.append(sect_pr)

                    template_content = FileHandler.read_word_with_format(template_path)
                    content = FileHandler.ensure_template_tables(content, template_content)
                except Exception as e:
                    print(f"加载模板失败，改用空白文档: {e}")
                    doc = Document()
                    has_toc = False
            else:
                doc = Document()
                has_toc = False

            content = FileHandler.normalize_generated_content(content or "")
            if has_toc and template_path:
                content = FileHandler._strip_generated_front_matter(content)

            # 非模板 TOC 场景才手工插入目录；模板 TOC 会保留在原始位置并在打开时更新
            if has_toc and template_path is None and re.search(r'<h[1-6]\b', content, re.IGNORECASE):
                FileHandler._insert_toc(doc)

            # 检查内容是否是HTML格式
            if content.strip().startswith('<'):
                # 使用BeautifulSoup解析HTML
                soup = BeautifulSoup(content, 'html.parser')

                # 获取body标签内容，如果没有body则使用全部内容
                body = soup.find('body')
                if not body:
                    body = soup

                # 递归处理所有元素
                FileHandler._process_html_element(doc, body, None)

                # 如果没有生成任何段落，添加纯文本
                if len(doc.paragraphs) == 0 and len(doc.tables) == 0:
                    text = soup.get_text()
                    p = doc.add_paragraph(text)
                    for run in p.runs:
                        run.font.name = '宋体'
                        run.font.size = Pt(12)
            else:
                # 如果是纯文本，按行添加到Word文档
                lines = content.split('\n')
                for line in lines:
                    line = line.strip()
                    if line:  # 只添加非空行
                        p = doc.add_paragraph(line)
                        for run in p.runs:
                            run.font.name = '宋体'
                            run.font.size = Pt(12)

            # 保存文档
            if has_toc:
                FileHandler._enable_update_fields_on_open(doc)
                FileHandler._mark_toc_fields_dirty(doc)
            doc.save(file_path)
            return True
        except Exception as e:
            print(f"导出Word文件失败: {e}")
            import traceback
            traceback.print_exc()
            return False

    @staticmethod
    def _create_output_document(template_path=None):
        """Create the output document, preserving template-level styles when possible."""
        if template_path and os.path.exists(template_path):
            try:
                doc = Document(template_path)
                FileHandler._clear_document_body(doc)
                return doc
            except Exception as e:
                print(f"加载模板文档失败，改用空白文档: {e}")
        return Document()

    @staticmethod
    def _document_has_toc(doc):
        """检测 Word 文档是否包含 TOC（目录）字段。"""
        try:
            for instr in doc.element.body.iter(qn('w:instrText')):
                if instr.text and re.search(r'\bTOC\b', instr.text, re.IGNORECASE):
                    return True
        except Exception:
            pass
        return False

    @staticmethod
    def _insert_toc(doc):
        """在文档当前位置插入 TOC（目录）字段和分页符。
        调用方应确保此时文档内容为空或目录应插入在最前面。"""
        try:
            # 创建"目录"标题
            toc_heading = doc.add_paragraph()
            toc_heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = toc_heading.add_run("目录")
            run.bold = True
            run.font.size = Pt(18)
            run.font.name = '黑体'
            rPr = run._element.get_or_add_rPr()
            rFonts = rPr.find(qn('w:rFonts'))
            if rFonts is None:
                rFonts = OxmlElement('w:rFonts')
                rPr.append(rFonts)
            rFonts.set(qn('w:eastAsia'), '黑体')

            # 创建 TOC 字段段落
            toc_para = doc.add_paragraph()

            run_begin = toc_para.add_run()
            fldChar_begin = OxmlElement('w:fldChar')
            fldChar_begin.set(qn('w:fldCharType'), 'begin')
            fldChar_begin.set(qn('w:dirty'), 'true')
            run_begin._element.append(fldChar_begin)

            run_instr = toc_para.add_run()
            instrText = OxmlElement('w:instrText')
            instrText.set(qn('xml:space'), 'preserve')
            instrText.text = ' TOC \\o "1-3" \\h \\z \\u '
            run_instr._element.append(instrText)

            run_sep = toc_para.add_run()
            fldChar_sep = OxmlElement('w:fldChar')
            fldChar_sep.set(qn('w:fldCharType'), 'separate')
            run_sep._element.append(fldChar_sep)

            run_placeholder = toc_para.add_run("请右键点击此处选择\"更新域\"以生成目录。")
            run_placeholder.font.size = Pt(12)
            run_placeholder.font.name = '宋体'
            rPr2 = run_placeholder._element.get_or_add_rPr()
            rFonts2 = rPr2.find(qn('w:rFonts'))
            if rFonts2 is None:
                rFonts2 = OxmlElement('w:rFonts')
                rPr2.append(rFonts2)
            rFonts2.set(qn('w:eastAsia'), '宋体')

            run_end = toc_para.add_run()
            fldChar_end = OxmlElement('w:fldChar')
            fldChar_end.set(qn('w:fldCharType'), 'end')
            run_end._element.append(fldChar_end)

            # 添加分页符，把目录和正文分开
            doc.add_page_break()
        except Exception as e:
            print(f"插入目录失败: {e}")

    @staticmethod
    def _enable_update_fields_on_open(doc):
        """让 Word 打开文档时自动更新目录等域。"""
        try:
            settings = doc.settings._element
            update_fields = settings.find(qn('w:updateFields'))
            if update_fields is None:
                update_fields = OxmlElement('w:updateFields')
                settings.append(update_fields)
            update_fields.set(qn('w:val'), 'true')
        except Exception as e:
            print(f"设置打开时更新域失败: {e}")

    @staticmethod
    def _mark_toc_fields_dirty(doc):
        """标记 TOC 字段需要刷新，Word 打开后会重建目录结果。"""
        try:
            in_toc = False
            for element in doc.element.body.iter():
                if element.tag == qn('w:instrText') and element.text and re.search(r'\bTOC\b', element.text, re.IGNORECASE):
                    in_toc = True
                if element.tag == qn('w:fldChar'):
                    field_type = element.get(qn('w:fldCharType'))
                    if in_toc:
                        element.set(qn('w:dirty'), 'true')
                    if field_type == 'end' and in_toc:
                        in_toc = False
        except Exception as e:
            print(f"标记目录域更新失败: {e}")

    @staticmethod
    def _clear_document_body(doc):
        body = doc.element.body
        sect_pr = body.sectPr
        for child in list(body):
            if child is not sect_pr:
                body.remove(child)
        if sect_pr is not None and sect_pr.getparent() is None:
            body.append(sect_pr)

    @staticmethod
    def normalize_generated_content(content):
        """Normalize AI output before preview/export."""
        if not content:
            return ""

        normalized = content.strip()
        normalized = FileHandler._strip_markdown_code_fence(normalized)
        normalized = FileHandler._repair_malformed_heading_closures(normalized)

        if '<table' not in normalized.lower():
            normalized = FileHandler._convert_bracket_tables_to_html(normalized)
            normalized = FileHandler._convert_markdown_tables_to_html(normalized)

        if '<table' in normalized.lower() and not normalized.lstrip().startswith('<'):
            normalized = FileHandler._wrap_mixed_table_content(normalized)

        normalized = FileHandler._highlight_missing_info_placeholders(normalized)
        return normalized.strip()

    @staticmethod
    def _repair_malformed_heading_closures(content):
        """Repair common AI HTML errors like <h3>title</p>, which can swallow following content."""
        if not content or not re.search(r'<h[1-6]\b', content, re.IGNORECASE):
            return content

        pattern = re.compile(r'(<h([1-6])\b[^>]*>(?:(?!</h\2>).)*?)</p>', re.IGNORECASE | re.DOTALL)
        previous = None
        repaired = content
        while previous != repaired:
            previous = repaired
            repaired = pattern.sub(lambda match: f"{match.group(1)}</h{match.group(2)}>", repaired)
        return repaired

    @staticmethod
    def _strip_generated_front_matter(content):
        """When the template already preserves cover + TOC, drop duplicated generated cover content."""
        if not content or '<table' not in content.lower():
            return content

        try:
            soup = BeautifulSoup(content, 'html.parser')
            root = soup.find('body') or soup
            container = root
            direct_tags = [child for child in root.children if getattr(child, 'name', None)]
            if len(direct_tags) == 1 and direct_tags[0].name == 'div':
                container = direct_tags[0]

            children = [child for child in list(container.children) if getattr(child, 'name', None)]
            first_body_index = None
            for index, child in enumerate(children):
                if FileHandler._is_page_break_element(child, FileHandler._parse_styles(child, {})):
                    following_heading = any(
                        getattr(later, 'name', None) in ('h1', 'h2', 'h3', 'h4', 'h5', 'h6')
                        for later in children[index + 1:]
                    )
                    previous_table = any(getattr(prev, 'name', None) == 'table' for prev in children[:index])
                    if previous_table and following_heading:
                        first_body_index = index + 1
                        break

            if first_body_index is None:
                for index, child in enumerate(children):
                    if child.name in ('h1', 'h2', 'h3', 'h4', 'h5', 'h6') and any(
                        getattr(prev, 'name', None) == 'table' for prev in children[:index]
                    ):
                        first_body_index = index
                        break

            if first_body_index is None:
                return content

            for child in children[:first_body_index]:
                child.extract()
            return str(soup)
        except Exception:
            return content

    @staticmethod
    def _highlight_missing_info_placeholders(content):
        """Mark artificial-fill placeholders so they are visible in preview and Word export."""
        if not content:
            return ""
        if not any(keyword in content for keyword in FileHandler.PLACEHOLDER_KEYWORDS):
            return content

        if '<' not in content or '>' not in content:
            return FileHandler.PLACEHOLDER_PATTERN.sub(
                lambda match: FileHandler._placeholder_span(match.group(0)),
                content
            )

        try:
            soup = BeautifulSoup(content, 'html.parser')
            for text_node in list(soup.find_all(string=True)):
                parent = text_node.parent
                if parent and parent.name in ('script', 'style'):
                    continue
                if parent and FileHandler._has_highlight_style(parent):
                    continue

                text = str(text_node)
                if not any(keyword in text for keyword in FileHandler.PLACEHOLDER_KEYWORDS):
                    continue

                parts = FileHandler.PLACEHOLDER_PATTERN.split(text)
                if len(parts) <= 1:
                    continue

                replacements = []
                for part in parts:
                    if not part:
                        continue
                    if FileHandler.PLACEHOLDER_PATTERN.fullmatch(part):
                        span = soup.new_tag('span')
                        span['style'] = FileHandler.PLACEHOLDER_HIGHLIGHT_STYLE
                        span.string = part
                        replacements.append(span)
                    else:
                        replacements.append(NavigableString(part))

                text_node.replace_with(*replacements)
            return str(soup)
        except Exception:
            return FileHandler.PLACEHOLDER_PATTERN.sub(
                lambda match: FileHandler._placeholder_span(match.group(0)),
                content
            )

    @staticmethod
    def _placeholder_span(text):
        return f'<span style="{FileHandler.PLACEHOLDER_HIGHLIGHT_STYLE}">{html.escape(text)}</span>'

    @staticmethod
    def _has_highlight_style(element):
        style = element.get('style', '') if hasattr(element, 'get') else ''
        return 'background-color' in style or 'background:' in style

    @staticmethod
    def has_table(content):
        normalized = FileHandler.normalize_generated_content(content or "")
        return '<table' in normalized.lower()

    @staticmethod
    def ensure_template_tables(content, template_content):
        """Keep template table structures when the generated content omitted all tables."""
        content = content or ""
        if FileHandler.has_table(content):
            return content

        template_tables_html = FileHandler._extract_tables_html(template_content)
        if not template_tables_html:
            return content

        normalized = FileHandler.normalize_generated_content(content)
        tables_block = ''.join(template_tables_html)

        if normalized.strip().startswith('<'):
            soup = BeautifulSoup(normalized, 'html.parser')
            body = soup.find('body') or soup
            table_soup = BeautifulSoup(tables_block, 'html.parser')
            for table in table_soup.find_all('table'):
                body.append(table)
            return str(soup)

        paragraphs = []
        for line in normalized.splitlines():
            text = line.strip()
            if text:
                paragraphs.append(f'<p>{html.escape(text)}</p>')
        paragraphs.append(tables_block)
        return '<html><body>' + ''.join(paragraphs) + '</body></html>'

    @staticmethod
    def _extract_tables_html(content):
        if not content:
            return []
        try:
            soup = BeautifulSoup(content, 'html.parser')
            return [str(table) for table in soup.find_all('table')]
        except Exception:
            return []

    @staticmethod
    def _strip_markdown_code_fence(content):
        fence_match = re.fullmatch(
            r'\s*```(?:html?|xhtml)?\s*(.*?)\s*```\s*',
            content,
            flags=re.IGNORECASE | re.DOTALL
        )
        if fence_match:
            return fence_match.group(1).strip()

        block_match = re.search(
            r'```(?:html?|xhtml)\s*(.*?)\s*```',
            content,
            flags=re.IGNORECASE | re.DOTALL
        )
        if block_match:
            return block_match.group(1).strip()

        return content

    @staticmethod
    def _convert_bracket_tables_to_html(content):
        table_pattern = re.compile(
            r'\[(?:表格|琛ㄦ牸|table)\](.*?)\[/(?:表格|琛ㄦ牸|table)\]',
            flags=re.IGNORECASE | re.DOTALL
        )

        def replace_table(match):
            rows = []
            for raw_line in match.group(1).strip().splitlines():
                line = raw_line.strip()
                if not line:
                    continue
                cells = [cell.strip() for cell in line.strip('|').split('|')]
                if cells:
                    rows.append(cells)
            return FileHandler._rows_to_html_table(rows)

        return table_pattern.sub(replace_table, content)

    @staticmethod
    def _convert_markdown_tables_to_html(content):
        lines = content.splitlines()
        result = []
        i = 0
        while i < len(lines):
            if FileHandler._is_markdown_table_start(lines, i):
                rows = [FileHandler._split_markdown_table_row(lines[i])]
                i += 2
                while i < len(lines) and FileHandler._looks_like_table_row(lines[i]):
                    rows.append(FileHandler._split_markdown_table_row(lines[i]))
                    i += 1
                result.append(FileHandler._rows_to_html_table(rows))
            else:
                result.append(lines[i])
                i += 1
        return '\n'.join(result)

    @staticmethod
    def _is_markdown_table_start(lines, index):
        return (
            index + 1 < len(lines)
            and FileHandler._looks_like_table_row(lines[index])
            and FileHandler._looks_like_markdown_separator(lines[index + 1])
        )

    @staticmethod
    def _looks_like_table_row(line):
        return line.strip().count('|') >= 2

    @staticmethod
    def _looks_like_markdown_separator(line):
        stripped = line.strip().strip('|').strip()
        if not stripped:
            return False
        cells = [cell.strip() for cell in stripped.split('|')]
        return all(re.fullmatch(r':?-{3,}:?', cell or '') for cell in cells)

    @staticmethod
    def _split_markdown_table_row(line):
        return [cell.strip() for cell in line.strip().strip('|').split('|')]

    @staticmethod
    def _rows_to_html_table(rows):
        if not rows:
            return ""

        html_rows = []
        for row_index, row in enumerate(rows):
            cells_html = []
            for cell in row:
                cell_text = html.escape(cell).replace('\n', '<br>')
                style = "border: 1px solid black; padding: 6px; vertical-align: top;"
                if row_index == 0:
                    style += " font-weight: bold; text-align: center;"
                cells_html.append(f'<td style="{style}"><p>{cell_text}</p></td>')
            html_rows.append('<tr>' + ''.join(cells_html) + '</tr>')

        return (
            '<table width="100%" cellspacing="0" cellpadding="0" style="border-spacing: 0; width: 100%; margin: 12px 0; font-size: 12pt;">'
            + ''.join(html_rows)
            + '</table>'
        )

    @staticmethod
    def _wrap_mixed_table_content(content):
        parts = []
        table_pattern = re.compile(r'(<table\b.*?</table>)', flags=re.IGNORECASE | re.DOTALL)
        for part in table_pattern.split(content):
            if not part:
                continue
            if part.lstrip().lower().startswith('<table'):
                parts.append(part.strip())
                continue

            for line in part.splitlines():
                text = line.strip()
                if text:
                    parts.append(f'<p>{html.escape(text)}</p>')

        return '<html><body>' + ''.join(parts) + '</body></html>'

    @staticmethod
    def _process_html_element(doc, element, current_paragraph, parent_styles=None):
        """递归处理HTML元素，保留格式"""
        if parent_styles is None:
            parent_styles = {}

        # 如果是字符串节点
        if isinstance(element, str):
            text = str(element)
            # 只处理非空白文本
            if text and text.strip() and current_paragraph is not None:
                run = current_paragraph.add_run(text)
                FileHandler._apply_styles(run, parent_styles)
            return current_paragraph

        # 获取元素名称
        name = element.name if hasattr(element, 'name') else None
        if not name:
            return current_paragraph

        # 解析样式
        styles = FileHandler._parse_styles(element, parent_styles)
        if FileHandler._is_page_break_element(element, styles):
            doc.add_page_break()
            return None

        # 处理不同的标签
        if name == 'center':
            # center标签：传递居中样式给子元素，不创建段落
            new_styles = styles.copy()
            new_styles['text-align'] = 'center'
            for child in element.children:
                current_paragraph = FileHandler._process_html_element(doc, child, current_paragraph, new_styles)
            return current_paragraph

        elif name in ['p', 'div']:
            if styles.get('page-break-before') == 'always':
                doc.add_page_break()
            # 创建新段落
            paragraph = doc.add_paragraph()

            # 先处理子元素
            for child in element.children:
                FileHandler._process_html_element(doc, child, paragraph, styles)

            # 处理完子元素后再应用段落样式（确保段落有内容）
            if len(paragraph.runs) > 0:
                FileHandler._apply_paragraph_styles(paragraph, styles, name)
                if styles.get('page-break-after') == 'always':
                    doc.add_page_break()
            else:
                # 如果段落是空的，删除它
                # 但由于python-docx不支持直接删除，我们跳过空段落的样式应用
                pass

            return None  # 段落已结束

        elif name == 'br':
            # 换行
            if styles.get('page-break-before') == 'always' or styles.get('page-break-after') == 'always':
                doc.add_page_break()
            elif current_paragraph:
                current_paragraph.add_run('\n')
            return current_paragraph

        elif name in ['b', 'strong']:
            # 加粗
            new_styles = styles.copy()
            new_styles['bold'] = True
            for child in element.children:
                current_paragraph = FileHandler._process_html_element(doc, child, current_paragraph, new_styles)
            return current_paragraph

        elif name in ['i', 'em']:
            # 斜体
            new_styles = styles.copy()
            new_styles['italic'] = True
            for child in element.children:
                current_paragraph = FileHandler._process_html_element(doc, child, current_paragraph, new_styles)
            return current_paragraph

        elif name == 'u':
            # 下划线
            new_styles = styles.copy()
            new_styles['underline'] = True
            for child in element.children:
                current_paragraph = FileHandler._process_html_element(doc, child, current_paragraph, new_styles)
            return current_paragraph

        elif name == 'font':
            # 字体标签
            new_styles = styles.copy()
            if element.get('face'):
                new_styles['font-family'] = element.get('face')
            if element.get('size'):
                # HTML font size 1-7
                size_map = {1: 8, 2: 10, 3: 12, 4: 14, 5: 18, 6: 24, 7: 36}
                try:
                    size = int(element.get('size'))
                    new_styles['font-size'] = f"{size_map.get(size, 12)}pt"
                except:
                    pass
            for child in element.children:
                current_paragraph = FileHandler._process_html_element(doc, child, current_paragraph, new_styles)
            return current_paragraph

        elif name == 'span':
            # span标签（通常用于内联样式）
            new_styles = styles.copy()
            for child in element.children:
                current_paragraph = FileHandler._process_html_element(doc, child, current_paragraph, new_styles)
            return current_paragraph

        elif name in ['h1', 'h2', 'h3', 'h4', 'h5', 'h6']:
            # 标题标签
            paragraph = doc.add_paragraph()

            # 根据标题级别设置字体大小
            heading_sizes = {'h1': 22, 'h2': 18, 'h3': 16, 'h4': 14, 'h5': 12, 'h6': 12}
            new_styles = styles.copy()
            new_styles['font-size'] = f"{heading_sizes.get(name, 14)}pt"

            # 设置 Word 大纲级别
            heading_level = int(name[1])
            pPr = paragraph._element.get_or_add_pPr()
            outline = OxmlElement('w:outlineLvl')
            outline.set(qn('w:val'), str(heading_level - 1))
            pPr.append(outline)

            # 处理子元素
            for child in element.children:
                FileHandler._process_html_element(doc, child, paragraph, new_styles)

            # 应用段落样式
            if len(paragraph.runs) > 0:
                FileHandler._apply_paragraph_styles(paragraph, new_styles, name)

            return None

        elif name == 'table':
            # 表格处理
            FileHandler._process_table(doc, element, styles)
            return None

        else:
            # 其他标签，递归处理子元素
            for child in element.children:
                current_paragraph = FileHandler._process_html_element(doc, child, current_paragraph, styles)
            return current_paragraph

    @staticmethod
    def _process_table(doc, table_element, styles):
        """处理表格，保留单元格内格式（加粗/斜体/字号等）。"""
        try:
            rows = table_element.find_all('tr')
            if not rows:
                return

            # 计算实际列数，同时收集 colspan 信息
            max_cols = 0
            row_cell_counts = []
            for row in rows:
                cells = row.find_all(['td', 'th'])
                col_count = 0
                for cell in cells:
                    colspan = int(cell.get('colspan', 1))
                    col_count += colspan
                row_cell_counts.append(col_count)
                max_cols = max(max_cols, col_count)

            if max_cols == 0:
                return

            table = doc.add_table(rows=len(rows), cols=max_cols)
            table.style = 'Table Grid'

            # 设置表格宽度为页面宽度
            tbl = table._tbl
            tblPr = tbl.tblPr if tbl.tblPr is not None else OxmlElement('w:tblPr')
            tblW = OxmlElement('w:tblW')
            tblW.set(qn('w:w'), '5000')
            tblW.set(qn('w:type'), 'pct')
            tblPr.append(tblW)

            for i, row in enumerate(rows):
                row_styles = FileHandler._parse_styles(row, {})
                row_height = FileHandler._css_length_to_pt(row_styles.get('height') or row.get('height'))
                if row_height:
                    try:
                        tr_pr = table.rows[i]._tr.get_or_add_trPr()
                        tr_height = OxmlElement('w:trHeight')
                        tr_height.set(qn('w:val'), str(int(round(row_height * 20))))
                        tr_height.set(qn('w:hRule'), 'atLeast')
                        tr_pr.append(tr_height)
                    except Exception:
                        pass
                cells = row.find_all(['td', 'th'])
                col_index = 0
                for j, cell_element in enumerate(cells):
                    if col_index >= max_cols:
                        break

                    colspan = int(cell_element.get('colspan', 1))
                    rowspan = int(cell_element.get('rowspan', 1))
                    cell_styles = FileHandler._parse_styles(cell_element, {})
                    is_header = cell_element.name == 'th' or cell_styles.get('font-weight') == 'bold'

                    word_cell = table.rows[i].cells[col_index]

                    # 处理合并单元格
                    if colspan > 1 or rowspan > 1:
                        try:
                            end_row = min(i + rowspan - 1, len(rows) - 1)
                            end_col = min(col_index + colspan - 1, max_cols - 1)
                            if end_row != i or end_col != col_index:
                                word_cell_end = table.rows[end_row].cells[end_col]
                                word_cell.merge(word_cell_end)
                        except Exception:
                            pass

                    # 清除默认空段落
                    FileHandler._remove_empty_cell_paragraphs(word_cell)

                    # 处理单元格内容（支持多段落和内联格式）
                    FileHandler._fill_word_cell(word_cell, cell_element, cell_styles)

                    col_index += colspan

        except Exception as e:
            print(f"表格处理失败: {e}")
            import traceback
            traceback.print_exc()

    @staticmethod
    def _remove_empty_cell_paragraphs(word_cell, keep_one_if_all_empty=False):
        paragraphs = list(word_cell.paragraphs)
        non_empty_exists = any(paragraph.text.strip() for paragraph in paragraphs)
        kept_empty = False
        for paragraph in paragraphs:
            if not paragraph.text.strip():
                if keep_one_if_all_empty and not non_empty_exists and not kept_empty:
                    kept_empty = True
                    continue
                parent = paragraph._element.getparent()
                if parent is not None:
                    parent.remove(paragraph._element)

    @staticmethod
    def _fill_word_cell(word_cell, cell_element, parent_styles):
        """填充 Word 单元格，保留内联格式。"""
        children = list(cell_element.children) if hasattr(cell_element, 'children') else []
        # 过滤掉纯空白 NavigableString
        paragraphs_content = []
        current_inline = []
        for child in children:
            if isinstance(child, str) and not child.strip():
                continue
            if hasattr(child, 'name') and child.name in ('p', 'div', 'br', 'center', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'):
                if current_inline:
                    paragraphs_content.append(('inline', current_inline))
                    current_inline = []
                paragraphs_content.append(('block', child))
            elif child is not None:
                current_inline.append(child)

        if current_inline:
            paragraphs_content.append(('inline', current_inline))

        if not paragraphs_content:
            # 纯文本：创建一个段落
            text = cell_element.get_text(strip=True)
            if text:
                p = word_cell.add_paragraph()
                run = p.add_run(text)
                FileHandler._apply_cell_font(run, parent_styles)
                if parent_styles.get('text-align') == 'center':
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif parent_styles.get('text-align') == 'right':
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                if parent_styles.get('font-weight') == 'bold':
                    run.bold = True
                FileHandler._apply_paragraph_styles(p, parent_styles, 'p')
            return

        for item_type, item_data in paragraphs_content:
            if item_type == 'block':
                block = item_data
                tag = block.name
                block_styles = FileHandler._parse_styles(block, parent_styles)

                if tag == 'br':
                    # 在前一个段落后添加空段落
                    p = word_cell.add_paragraph()
                    continue
                elif tag == 'center':
                    block_styles['text-align'] = 'center'
                elif tag in ('h1', 'h2', 'h3', 'h4', 'h5', 'h6'):
                    heading_sizes = {'h1': 22, 'h2': 18, 'h3': 16, 'h4': 14, 'h5': 12, 'h6': 12}
                    block_styles['font-size'] = f"{heading_sizes.get(tag, 14)}pt"

                p = word_cell.add_paragraph()
                FileHandler._add_formatted_runs(p, block, block_styles)

                if block_styles.get('text-align') == 'center':
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif block_styles.get('text-align') == 'right':
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                FileHandler._apply_paragraph_styles(p, block_styles, tag)

            elif item_type == 'inline':
                p = word_cell.add_paragraph()
                for child in item_data:
                    FileHandler._add_formatted_runs(p, child, parent_styles)

                if parent_styles.get('text-align') == 'center':
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                elif parent_styles.get('text-align') == 'right':
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                FileHandler._apply_paragraph_styles(p, parent_styles, 'p')

        # 确保至少有一个段落
        if not word_cell.paragraphs:
            p = word_cell.add_paragraph()
        FileHandler._remove_empty_cell_paragraphs(word_cell, keep_one_if_all_empty=True)

    @staticmethod
    def _add_formatted_runs(paragraph, element, parent_styles):
        """递归向段落添加格式化文本运行。"""
        styles = FileHandler._parse_styles(element, parent_styles)

        if isinstance(element, str) or (hasattr(element, 'name') and element.name is None):
            text = str(element) if isinstance(element, str) else element.get_text()
            if text and text.strip():
                run = paragraph.add_run(text)
                FileHandler._apply_cell_font(run, styles)
                if styles.get('bold') or styles.get('font-weight') in ('bold', 'bolder', '700', '800', '900'):
                    run.bold = True
                if styles.get('italic') or styles.get('font-style') == 'italic':
                    run.italic = True
                if styles.get('underline') or styles.get('text-decoration') == 'underline':
                    run.underline = True
            return

        name = element.name if hasattr(element, 'name') else None
        if not name:
            text = element.get_text() if hasattr(element, 'get_text') else str(element)
            if text.strip():
                run = paragraph.add_run(text)
                FileHandler._apply_cell_font(run, styles)
            return

        # 合并当前标签样式
        merged_styles = styles.copy()
        if name in ('b', 'strong'):
            merged_styles['bold'] = True
        elif name in ('i', 'em'):
            merged_styles['italic'] = True
        elif name == 'u':
            merged_styles['underline'] = True
        elif name == 'br':
            run = paragraph.add_run('\n')
            FileHandler._apply_cell_font(run, merged_styles)
            return
        elif name == 'span' or name == 'font':
            pass  # 从 style 属性中提取样式已在 _parse_styles 中处理

        for child in element.children:
            FileHandler._add_formatted_runs(paragraph, child, merged_styles)

    @staticmethod
    def _apply_cell_font(run, styles):
        """将字体样式应用到 run。"""
        font_family = styles.get('font-family', '宋体')
        chinese_font_match = re.search(r'[一-龥]+', font_family)
        if chinese_font_match:
            font_name = chinese_font_match.group(0)
        else:
            if 'SimSun' in font_family or 'NSimSun' in font_family:
                font_name = '宋体'
            elif 'SimHei' in font_family:
                font_name = '黑体'
            elif 'KaiTi' in font_family:
                font_name = '楷体'
            elif 'FangSong' in font_family:
                font_name = '仿宋'
            else:
                font_name = '宋体'
        run.font.name = font_name
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

        font_size = styles.get('font-size', '12pt')
        size_match = re.search(r'([\d.]+)(px|pt)?', font_size)
        if size_match:
            size = float(size_match.group(1))
            unit = size_match.group(2) if size_match.group(2) else 'pt'
            if unit == 'px':
                size = size * 0.75
            run.font.size = Pt(size)
        else:
            run.font.size = Pt(12)
        FileHandler._apply_run_highlight(run, styles)

    @staticmethod
    def _parse_styles(element, parent_styles):
        """解析元素的样式"""
        styles = parent_styles.copy()

        # 解析style属性
        if hasattr(element, 'get') and element.get('style'):
            style_str = element.get('style')
            for style in style_str.split(';'):
                style = style.strip()
                if ':' in style:
                    key, value = style.split(':', 1)
                    styles[key.strip()] = value.strip()

        if hasattr(element, 'name') and element.name == 'mark':
            styles.setdefault('background-color', '#fff2cc')

        return styles

    @staticmethod
    def _is_page_break_element(element, styles):
        name = element.name if hasattr(element, 'name') else None
        classes = element.get('class', []) if hasattr(element, 'get') else []
        if isinstance(classes, str):
            classes = classes.split()
        return (
            name in ('pagebreak', 'page-break')
            or 'page-break' in classes
            or styles.get('break-before') == 'page'
            or (styles.get('page-break-before') == 'always' and name not in ('p', 'div', 'br'))
        )

    @staticmethod
    def _css_length_to_pt(value):
        if not value:
            return None
        match = re.search(r'([\d.]+)\s*(px|pt|cm|mm|in)?', str(value))
        if not match:
            return None
        size = float(match.group(1))
        unit = match.group(2) or 'pt'
        if unit == 'px':
            return size * 0.75
        if unit == 'cm':
            return size * 28.3464567
        if unit == 'mm':
            return size * 2.83464567
        if unit == 'in':
            return size * 72
        return size

    @staticmethod
    def _apply_paragraph_styles(paragraph, styles, tag_name):
        """应用段落样式"""
        # 对齐方式
        if styles.get('text-align') == 'center':
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif styles.get('text-align') == 'right':
            paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif styles.get('text-align') == 'justify':
            paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

        # 段落缩进
        if 'text-indent' in styles:
            indent_str = styles['text-indent']
            # 提取数字
            match = re.search(r'([\d.]+)(ch|em|px|pt|cm)?', indent_str)
            if match:
                value = float(match.group(1))
                unit = match.group(2) if match.group(2) else 'em'

                if unit == 'ch':
                    FileHandler._set_first_line_indent_chars(paragraph, value)
                elif unit == 'em':
                    # em单位，1em = 0.5英寸（约2个字符宽度）
                    paragraph.paragraph_format.first_line_indent = Inches(value * 0.35)
                elif unit == 'px':
                    # px单位转换为英寸
                    paragraph.paragraph_format.first_line_indent = Inches(value / 96)
                elif unit == 'pt':
                    # pt单位转换为英寸
                    paragraph.paragraph_format.first_line_indent = Inches(value / 72)
                elif unit == 'cm':
                    # cm转换为英寸
                    paragraph.paragraph_format.first_line_indent = Inches(value / 2.54)

        if 'line-height' in styles:
            line_height = str(styles['line-height']).strip()
            numeric_match = re.fullmatch(r'[\d.]+', line_height)
            length_pt = FileHandler._css_length_to_pt(line_height)
            if numeric_match:
                try:
                    paragraph.paragraph_format.line_spacing = float(line_height)
                except Exception:
                    pass
            elif length_pt:
                paragraph.paragraph_format.line_spacing = Pt(length_pt)

        margin_top = FileHandler._css_length_to_pt(styles.get('margin-top'))
        margin_bottom = FileHandler._css_length_to_pt(styles.get('margin-bottom'))
        if margin_top is not None:
            paragraph.paragraph_format.space_before = Pt(margin_top)
        if margin_bottom is not None:
            paragraph.paragraph_format.space_after = Pt(margin_bottom)

    @staticmethod
    def _set_first_line_indent_chars(paragraph, char_count):
        """按“字符”单位设置 Word 首行缩进。"""
        p_pr = paragraph._element.get_or_add_pPr()
        ind = p_pr.find(qn('w:ind'))
        if ind is None:
            ind = OxmlElement('w:ind')
            p_pr.append(ind)

        # Word 使用百分之一字符作为单位，2字符 = 200
        ind.set(qn('w:firstLineChars'), str(int(round(char_count * 100))))

        # 清理基于长度单位的缩进，避免和字符缩进冲突
        if ind.get(qn('w:firstLine')) is not None:
            del ind.attrib[qn('w:firstLine')]
        paragraph.paragraph_format.first_line_indent = None

    @staticmethod
    def _apply_styles(run, styles):
        """应用文本样式到run"""
        # 加粗 - 支持多种格式
        if styles.get('bold') or styles.get('font-weight') in ['bold', 'bolder', '700', '800', '900']:
            run.bold = True

        # 斜体 - 支持多种格式
        if styles.get('italic') or styles.get('font-style') == 'italic':
            run.italic = True

        # 下划线 - 支持多种格式
        if styles.get('underline') or styles.get('text-decoration') == 'underline':
            run.underline = True

        # 字体名称 - 需要同时设置英文和中文字体
        font_family = styles.get('font-family', '宋体')
        # 提取中文字体名称
        chinese_font_match = re.search(r'[\u4e00-\u9fa5]+', font_family)
        if chinese_font_match:
            font_name = chinese_font_match.group(0)
        else:
            # 如果没有中文字体，检查常见英文字体
            if 'SimSun' in font_family or 'NSimSun' in font_family:
                font_name = '宋体'
            elif 'SimHei' in font_family:
                font_name = '黑体'
            elif 'KaiTi' in font_family:
                font_name = '楷体'
            elif 'FangSong' in font_family:
                font_name = '仿宋'
            else:
                font_name = '宋体'

        # 设置字体（英文）
        run.font.name = font_name
        # 设置字体（中文）- 这是关键！
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

        # 字体大小
        font_size = styles.get('font-size')
        if font_size:
            # 提取数字
            size_match = re.search(r'([\d.]+)(px|pt)?', font_size)
            if size_match:
                size = float(size_match.group(1))
                unit = size_match.group(2) if size_match.group(2) else 'pt'

                if unit == 'px':
                    # px转pt (1pt ≈ 1.333px)
                    size = size * 0.75

                run.font.size = Pt(size)
        else:
            # 默认字体大小
            run.font.size = Pt(12)

        # 字体颜色
        if 'color' in styles:
            try:
                run.font.color.rgb = FileHandler._hex_to_rgb(styles['color'])
            except:
                pass
        FileHandler._apply_run_highlight(run, styles)

    @staticmethod
    def _apply_run_highlight(run, styles):
        background = styles.get('background-color') or styles.get('background')
        if background:
            run.font.highlight_color = WD_COLOR_INDEX.YELLOW
    
    @staticmethod
    def _hex_to_rgb(hex_color):
        """将十六进制颜色转换为RGB"""
        hex_color = hex_color.lstrip('#')
        if len(hex_color) == 3:
            hex_color = ''.join([c*2 for c in hex_color])
        r = int(hex_color[0:2], 16)
        g = int(hex_color[2:4], 16)
        b = int(hex_color[4:6], 16)
        return RGBColor(r, g, b)
