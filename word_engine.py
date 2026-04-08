# word_engine.py
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_UNDERLINE, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml.ns import qn
import pandas as pd
from typing import Callable, Optional, List, Dict, Union, Tuple, Any
from .common_utils import validate_file_path, get_output_path, OfficeEngineError, logging
import os
# ======================== 新增：性能优化相关导入 ========================
import threading
import gc
from .common_utils import performance_counter, perf_config, DocumentResourcePool, BatchProcessor


class WordEngine:
    def __init__(self):
        self.supported_ext = ['.docx', '.doc']  # 支持.docx和.doc格式
         # ======================== 新增：性能优化相关属性 ========================
        self._document_cache = {}  # 文档缓存
        self._lock = threading.Lock()  # 线程锁

    def close(self):
        """关闭引擎，释放所有资源"""
        # ======================== 新增：资源清理逻辑 ========================
        with self._lock:
            self._document_cache.clear()
        gc.collect()
        # ======================== 资源清理逻辑结束 ========================
        #     
    def read_word(self, file_path: str, paragraph_range: Optional[Tuple[int, int]] = None,
                 table_index: Optional[int] = None) -> Tuple[str, Union[str, List[List[str]]], str]:
        """
        读取Word文档内容，支持指定段落范围和表格
        :param file_path: Word文件绝对路径
        :param paragraph_range: 段落范围 (起始段, 结束段)，None表示全部段落
        :param table_index: 表格索引（从0开始），None表示不读取表格
        :return: (状态, 文本内容或表格数据, 提示信息)
        """
        try:
            # 验证路径
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg
            
            doc = Document(file_path)
            
            # 读取指定段落
            if paragraph_range is not None:
                start_para, end_para = paragraph_range
                paragraphs = []
                for i, para in enumerate(doc.paragraphs):
                    if start_para <= i < end_para:
                        text = para.text.strip()
                        if text:
                            paragraphs.append(text)
                content = "\n".join(paragraphs)
                result_msg = f"成功读取Word文件段落 {start_para}-{end_para}，共{len(paragraphs)}段"
            
            # 读取指定表格
            elif table_index is not None:
                if table_index >= len(doc.tables):
                    return "error", [], f"表格索引 {table_index} 超出范围，文档共有 {len(doc.tables)} 个表格"
                
                table = doc.tables[table_index]
                table_data = []
                for i, row in enumerate(table.rows):
                    row_data = []
                    for cell in row.cells:
                        text = cell.text.strip()
                        # 清理格式符号
                        text = text.replace('\n', ' ').replace('\t', ' ')
                        row_data.append(text)
                    table_data.append(row_data)
                content = table_data
                result_msg = f"成功读取Word文件表格 {table_index}，共{len(table_data)}行{len(table_data[0]) if table_data else 0}列"
            
            # 读取全文
            else:
                full_text = []
                # 读取段落文本
                for para in doc.paragraphs:
                    text = para.text.strip()
                    if text:
                        full_text.append(text)
                
                # 读取表格文本
                for table in doc.tables:
                    table_text = []
                    for row in table.rows:
                        row_text = [cell.text.strip() for cell in row.cells]
                        table_text.append("\t".join(row_text))
                    if table_text:
                        full_text.append("\n".join(table_text))
                
                content = "\n\n".join(full_text)
                result_msg = f"成功读取Word文件全文，文本长度：{len(content)} 字符"
            
            logging.info(result_msg)
            return "success", content, result_msg
            
        except FileNotFoundError:
            error_msg = f"文件不存在：{file_path}"
            logging.error(error_msg)
            return "error", "", error_msg
        except Exception as e:
            error_msg = f"读取Word失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    
    def edit_content(self, file_path: str, operation: str, 
                    content: Union[str, Dict[str, str]], 
                    position: Optional[Tuple[int, int]] = None,
                    heading_level: Optional[int] = None,
                    after_text: Optional[str] = None,
                    before_text: Optional[str] = None) -> Tuple[str, str, str]:
        """
        编辑Word文档内容，支持新增、插入、替换操作
        :param file_path: 输入Word路径
        :param operation: 操作类型（add/insert/replace）
        :param content: 内容（字符串或替换字典）
        :param position: 位置（段落索引，表格行列索引）
        :param heading_level: 标题级别（1-9）
        :param after_text: 在指定文本后插入（优先于position）
        :param before_text: 在指定文本前插入（优先于position）
        :return: (状态, 新文件路径, 提示信息)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg
            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)
            
            if operation == "add":
                # 添加内容到文档末尾
                if heading_level:
                    doc.add_heading(content, level=heading_level)
                else:
                    doc.add_paragraph(content)
                result_msg = f"内容添加完成，添加到文档末尾"
                
            elif operation == "insert":
                # 在指定位置插入内容
                # 优先使用文本锚点定位
                if after_text:
                    # 在指定文本后插入
                    target_idx = None
                    for idx, para in enumerate(doc.paragraphs):
                        if after_text in para.text:
                            target_idx = idx
                            break
                    
                    if target_idx is None:
                        return "error", "", f"未找到锚点文本：{after_text}"
                    
                    # 在目标段落后插入（即在 target_idx + 1 处插入）
                    if target_idx + 1 < len(doc.paragraphs):
                        # 在下一段之前插入
                        if heading_level:
                            new_para = doc.paragraphs[target_idx + 1].insert_paragraph_before(content, style=f"Heading {heading_level}")
                        else:
                            new_para = doc.paragraphs[target_idx + 1].insert_paragraph_before(content)
                    else:
                        # 目标是最后一段，直接在末尾添加
                        if heading_level:
                            doc.add_heading(content, level=heading_level)
                        else:
                            doc.add_paragraph(content)
                    
                    result_msg = f"内容插入完成，在'{after_text}'后插入"
                    
                elif before_text:
                    # 在指定文本前插入
                    target_idx = None
                    for idx, para in enumerate(doc.paragraphs):
                        if before_text in para.text:
                            target_idx = idx
                            break
                    
                    if target_idx is None:
                        return "error", "", f"未找到锚点文本：{before_text}"
                    
                    # 在目标段落前插入
                    if heading_level:
                        new_para = doc.paragraphs[target_idx].insert_paragraph_before(content, style=f"Heading {heading_level}")
                    else:
                        new_para = doc.paragraphs[target_idx].insert_paragraph_before(content)
                    
                    result_msg = f"内容插入完成，在'{before_text}'前插入"
                    
                elif position:
                    # 使用段落索引定位（原有逻辑）
                    para_idx, _ = position
                    if para_idx < 0 or para_idx > len(doc.paragraphs):
                        return "error", "", f"段落索引 {para_idx} 超出范围"
                    
                    if heading_level:
                        new_para = doc.paragraphs[para_idx].insert_paragraph_before(content, style=f"Heading {heading_level}")
                    else:
                        new_para = doc.paragraphs[para_idx].insert_paragraph_before(content)
                    
                    result_msg = f"内容插入完成，插入到段落 {para_idx} 之前"
                else:
                    return "error", "", "插入操作需要指定位置（position/after_text/before_text）"
                
            elif operation == "replace":
                # 替换文档中的文本
                if not isinstance(content, dict):
                    return "error", "", "替换操作需要提供{旧文本: 新文本}字典"
                
                replace_count = 0
                for old_text, new_text in content.items():
                    # 在段落中替换
                    for para in doc.paragraphs:
                        if old_text in para.text:
                            para.text = para.text.replace(old_text, new_text)
                            replace_count += 1
                    
                    # 在表格中替换
                    for table in doc.tables:
                        for row in table.rows:
                            for cell in row.cells:
                                if old_text in cell.text:
                                    cell.text = cell.text.replace(old_text, new_text)
                                    replace_count += 1
                
                result_msg = f"内容替换完成，共替换 {replace_count} 处"
                
            else:
                return "error", "", f"不支持的操作类型：{operation}，支持 add/insert/replace"
            
            # 保存文件
            doc.save(output_path)
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg
            
        except Exception as e:
            error_msg = f"内容编辑失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    
    def table_operations(self, file_path: str, operation: str,
                        data: Optional[Union[pd.DataFrame, List[List]]] = None,
                        table_index: Optional[int] = None,
                        rows: Optional[int] = None,
                        cols: Optional[int] = None,
                        style: Optional[Dict] = None) -> Tuple[str, str, str]:
        """
        Word表格操作，支持新建、转换、修改格式
        :param file_path: 输入Word路径
        :param operation: 操作类型（create/convert/modify）
        :param data: 表格数据（DataFrame或二维列表）
        :param table_index: 表格索引（修改操作使用）
        :param rows: 行数（新建表格使用）
        :param cols: 列数（新建表格使用）
        :param style: 表格样式
        :return: (状态, 新文件路径, 提示信息)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg
            
            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)
            
            if operation == "create":
                # 新建空表格
                if rows is None or cols is None:
                    return "error", "", "新建表格需要指定行数和列数"
                
                table = doc.add_table(rows=rows, cols=cols)
                table.style = 'Table Grid'
                
                # 应用样式
                if style:
                    self._apply_table_style(table, style)
                
                result_msg = f"新建表格完成，{rows}行{cols}列"
                
            elif operation == "convert":
                # 将数据转换为Word表格
                if data is None:
                    return "error", "", "转换操作需要提供数据"
                
                # 处理DataFrame数据
                if isinstance(data, pd.DataFrame):
                    df = data
                elif isinstance(data, list):
                    df = pd.DataFrame(data[1:], columns=data[0] if data else [])
                else:
                    return "error", "", f"不支持的数据类型：{type(data)}"
                
                # 创建表格
                table = doc.add_table(rows=1, cols=len(df.columns))
                table.style = 'Table Grid'
                
                # 设置表头
                header_cells = table.rows[0].cells
                for i, col_name in enumerate(df.columns):
                    header_cells[i].text = str(col_name)
                
                # 填充数据
                for _, row_data in df.iterrows():
                    row_cells = table.add_row().cells
                    for i, value in enumerate(row_data):
                        cell_text = str(value) if pd.notna(value) else ""
                        row_cells[i].text = cell_text
                
                # 应用样式
                if style:
                    self._apply_table_style(table, style)
                
                result_msg = f"数据转换表格完成，共{len(df)+1}行{len(df.columns)}列"
                
            elif operation == "modify":
                # 修改现有表格格式
                if table_index is None:
                    return "error", "", "修改表格需要指定表格索引"
                
                if table_index >= len(doc.tables):
                    return "error", "", f"表格索引 {table_index} 超出范围"
                
                table = doc.tables[table_index]
                
                # 应用样式
                if style:
                    self._apply_table_style(table, style)
                
                result_msg = f"表格 {table_index} 格式修改完成"
                
            else:
                return "error", "", f"不支持的操作类型：{operation}，支持 create/convert/modify"
            
            # 保存文件
            doc.save(output_path)
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg
            
        except Exception as e:
            error_msg = f"表格操作失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    
    def batch_modify_format(self, file_path: str, 
                           font_name: str = "微软雅黑", font_size: int = 12,
                           font_color: str = "000000", font_bold: bool = False,
                           font_italic: bool = False, font_underline: bool = False,
                           line_spacing: float = 1.5, first_line_indent: bool = True,
                           first_line_indent_pt: float = None,
                           alignment: str = "left",
                           space_before_pt: float = 0, space_after_pt: float = 0,
                           apply_to_tables: bool = True,
                           target_style: str = "Normal",
                           scope_by_section: int = -1) -> Tuple[str, str, str]:
        """
        批量修改Word文档格式
        :param file_path: 输入Word路径
        :param font_name: 字体名称
        :param font_size: 字号
        :param font_color: 字体颜色（十六进制）
        :param font_bold: 是否加粗
        :param font_italic: 是否斜体
        :param font_underline: 是否下划线
        :param line_spacing: 行间距。float类型为倍数（如1.5），
                             以"pt"/"fixed"结尾的字符串为固定磅值（如"28pt"或"28fixed"）
        :param first_line_indent: 是否首行缩进（默认约2字符/21磅）
        :param first_line_indent_pt: 首行缩进的精确磅值（设此值时优先于first_line_indent自动计算的值）
                                      None表示使用默认值(约0.35英寸≈21磅)
        :param alignment: 对齐方式（left/center/right/justify）
        :param space_before_pt: 段前间距（磅），默认0
        :param space_after_pt: 段后间距（磅），默认0
        :param apply_to_tables: 是否应用到表格
        :param target_style: 目标段落样式名，仅匹配该样式的段落会被修改。
                              默认"Normal"（正文），设为None或"all"则应用于所有非空段落。
                              可传入逗号分隔的多样式，如"Normal,Body Text"
        :param scope_by_section: 按section范围限制修改（-1=不限，0=只改第1节，1=只改第2节...）
                                  配合target_style可实现"只改摘要(section0)"等语义范围操作
        :return: (状态, 新文件路径, 提示信息)
        """
        import time

        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg
            
            output_path = file_path  # 格式修改直接覆盖原文件
            
            # 文件锁重试：win32com 操作后文件可能暂时被锁，最多等5秒
            doc = None
            for attempt in range(6):
                try:
                    doc = Document(file_path)
                    break
                except PermissionError as e:
                    if attempt < 5:
                        wait = 1.0
                        time.sleep(wait)
                        logging.warning(f"batch_modify_format: 文件被锁定，第{attempt+1}次重试(等待{wait}s)...")
                    else:
                        raise e
            
            if doc is None:
                return "error", "", "无法打开文档，文件可能被其他程序占用"
            
            # 解析颜色
            if font_color.startswith("#"):
                font_color = font_color[1:]
            color_r = int(font_color[0:2], 16)
            color_g = int(font_color[2:4], 16)
            color_b = int(font_color[4:6], 16)
            
            # 对齐方式映射
            align_map = {
                "left": WD_PARAGRAPH_ALIGNMENT.LEFT,
                "center": WD_PARAGRAPH_ALIGNMENT.CENTER,
                "right": WD_PARAGRAPH_ALIGNMENT.RIGHT,
                "justify": WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
                "两端对齐": WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
                "居中": WD_PARAGRAPH_ALIGNMENT.CENTER,
                "右对齐": WD_PARAGRAPH_ALIGNMENT.RIGHT,
                "左对齐": WD_PARAGRAPH_ALIGNMENT.LEFT,
            }
            alignment_enum = align_map.get(alignment, WD_PARAGRAPH_ALIGNMENT.LEFT)
            
            # 解析目标样式（支持逗号分隔的多样式）
            if target_style and target_style.lower() not in ("none", "null", "all", "*"):
                target_styles = [s.strip() for s in target_style.split(",")]
            else:
                target_styles = None  # None = 应用于所有非空段落

            # 解析行间距模式
            _ls_is_fixed = False
            _ls_value = line_spacing
            if isinstance(line_spacing, str):
                _ls_str = line_spacing.strip().lower()
                if _ls_str.endswith('pt') or 'fixed' in _ls_str:
                    _ls_is_fixed = True
                    try:
                        _ls_value = float(_ls_str.rstrip('pt').rstrip('fixed').strip())
                    except (ValueError, TypeError):
                        _ls_value = 28.0

            # 解析首行缩进量（精确值优先）
            if first_line_indent_pt is not None:
                _indent_pt_val = first_line_indent_pt
            elif first_line_indent:
                _indent_pt_val = Inches(0.35)  # 默认约2字符(21磅)
            else:
                _indent_pt_val = None  # 不缩进

            # 批量修改段落格式（按目标样式过滤 + 跳过空段落 + section范围限制）
            modified_count = 0

            # 预计算每个段落的section归属（仅在需要scope_by_section时）
            _para_section_map = None
            if scope_by_section >= 0:
                from docx.oxml.ns import qn as _qn_sect
                _body = doc.element.body  # w:body 元素
                _all_sect_prs = _body.findall(_qn_sect('w:sectPr'))  # 所有分节符位置
                _para_section_map = []
                _current_sec = 0
                _sect_pr_idx = 0
                for para in doc.paragraphs:
                    # 检查当前段落之前是否有新的sectPr（分节符）
                    while _sect_pr_idx < len(_all_sect_prs):
                        if _all_sect_prs[_sect_pr_idx] is para._element or \
                           _all_sect_prs[_sect_pr_idx].getparent() is para._element or \
                           (_body.index(para._element) > _body.index(_all_sect_prs[_sect_pr_idx])):
                            if _current_sec < len(doc.sections) - 1:
                                _current_sec += 1
                            _sect_pr_idx += 1
                        else:
                            break
                    _para_section_map.append(min(_current_sec, len(doc.sections) - 1))

            for para_idx, para in enumerate(doc.paragraphs):
                # 范围过滤：按section索引限制
                if _para_section_map is not None and para_idx < len(_para_section_map):
                    if _para_section_map[para_idx] != scope_by_section:
                        continue
                # 跳过空段落
                if not para.text.strip():
                    continue

                # 样式过滤：如果指定了目标样式，只修改匹配的段落
                if target_styles is not None:
                    para_style_name = para.style.name if para.style else ""
                    if para_style_name not in target_styles:
                        continue

                modified_count += 1

                for run in para.runs:
                    # 设置字体
                    run.font.name = font_name
                    run.font.size = Pt(font_size)
                    run.font.color.rgb = RGBColor(color_r, color_g, color_b)
                    run.font.bold = font_bold
                    run.font.italic = font_italic
                    run.font.underline = font_underline
                    
                    # 中文字体兼容
                    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
                
                # 设置段落格式（支持倍数和固定值两种行距模式）
                if _ls_is_fixed:
                    para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                    para.paragraph_format.line_spacing = Pt(_ls_value)
                else:
                    para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                    para.paragraph_format.line_spacing = _ls_value

                if _indent_pt_val is not None:
                    para.paragraph_format.first_line_indent = Pt(_indent_pt_val) \
                        if isinstance(_indent_pt_val, (int, float)) and _indent_pt_val < 1000 \
                        else _indent_pt_val
                
                # 设置对齐方式
                para.paragraph_format.alignment = alignment_enum
                
                # 设置段前段后间距
                if space_before_pt is not None:
                    para.paragraph_format.space_before = Pt(space_before_pt)
                if space_after_pt is not None:
                    para.paragraph_format.space_after = Pt(space_after_pt)
            
            # 批量修改表格格式
            if apply_to_tables:
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for para in cell.paragraphs:
                                for run in para.runs:
                                    run.font.name = font_name
                                    run.font.size = Pt(font_size)
                                    run.font.color.rgb = RGBColor(color_r, color_g, color_b)
                                    run.font.bold = font_bold
                                    run.font.italic = font_italic
                                    run.font.underline = font_underline
                                    run.font.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
                                
                                para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                                if _ls_is_fixed:
                                    para.paragraph_format.line_spacing = Pt(_ls_value)
                                else:
                                    para.paragraph_format.line_spacing = _ls_value
                                para.paragraph_format.alignment = alignment_enum
                            
                            # 单元格垂直居中
                            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            
            # 保存文件
            doc.save(output_path)
            
            format_desc = f"字体：{font_name}，字号：{font_size}，颜色：{font_color}"
            if font_bold:
                format_desc += "，加粗"
            if font_italic:
                format_desc += "，斜体"
            if font_underline:
                format_desc += "，下划线"
            
            style_info = f"，目标样式：{target_style}，已修改 {modified_count} 段" if target_styles else f"，已修改 {modified_count} 段"
            if scope_by_section >= 0:
                style_info += f"（仅第{scope_by_section + 1}节）"
            result_msg = f"Word格式批量修改完成，{format_desc}{style_info}"
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg
            
        except Exception as e:
            error_msg = f"Word格式修改失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    
    def _apply_table_style(self, table, style: Dict):
        """应用表格样式"""
        # 表格边框
        if "border" in style:
            border_style = style["border"]
            for row in table.rows:
                for cell in row.cells:
                    # 设置单元格边框
                    pass
        
        # 表格背景色
        if "bg_color" in style:
            bg_color = style["bg_color"]
            if bg_color.startswith("#"):
                bg_color = bg_color[1:]
    
    def create_test_word(self, file_path: str = "test_word.docx") -> Tuple[str, str, str]:
        """
        创建测试用的Word文件，包含示例内容（仅供测试使用）
        :param file_path: 输出文件路径
        :return: (状态, 文件路径, 提示信息)
        """
        try:
            # 创建新文档
            doc = Document()
            
            # 添加标题
            title = doc.add_heading('测试Word文档', level=0)
            
            # 添加副标题
            subtitle = doc.add_heading('Office文档操作引擎测试', level=1)
            
            # 添加正文
            doc.add_paragraph('这是一个测试文档，用于验证Word引擎的读取、编辑、表格操作和格式修改功能。')
            
            # 添加列表
            doc.add_heading('功能测试项', level=2)
            p = doc.add_paragraph('1. 基础读取功能')
            p.add_run(' ✓').bold = True
            
            p = doc.add_paragraph('2. 内容编辑功能')
            p.add_run(' ✓').bold = True
            
            p = doc.add_paragraph('3. 表格操作功能')
            p.add_run(' ✓').bold = True
            
            p = doc.add_paragraph('4. 格式批量修改')
            p.add_run(' ✓').bold = True
            
            # 添加表格
            doc.add_heading('测试表格', level=2)
            table = doc.add_table(rows=4, cols=3)
            table.style = 'Table Grid'
            
            # 设置表头
            header_cells = table.rows[0].cells
            header_cells[0].text = '项目'
            header_cells[1].text = '预算'
            header_cells[2].text = '实际'
            
            # 填充数据
            data = [
                ['项目A', '10000', '9800'],
                ['项目B', '8500', '8200'],
                ['项目C', '12000', '11500'],
                ['总计', '30500', '29500']
            ]
            
            for i in range(1, 4):
                row_cells = table.rows[i].cells
                for j in range(3):
                    row_cells[j].text = data[i-1][j]
            
            # 保存文件
            doc.save(file_path)
            
            logging.info(f"测试Word文件创建成功：{file_path}")
            return "success", file_path, f"测试Word文件创建成功：{file_path}"
            
        except Exception as e:
            error_msg = f"创建测试Word文件失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 新增：使用资源池处理文档方法 ========================
    def process_with_resource_pool(self, file_path: str,
                                 process_func: Callable) -> Tuple[str, Any, str]:
        """
        使用资源池处理Word文档，复用引擎实例
        减少引擎初始化开销，提升批量处理性能
        :param file_path: 文件路径
        :param process_func: 处理函数，接收WordEngine实例和文件路径
        :return: (状态, 结果, 提示信息)
        """

        from .common_utils import DocumentResourcePool
        pool = DocumentResourcePool()
        engine = pool.get_engine('word', self.__class__)
        
        try:
            # 执行处理函数
            result = process_func(engine, file_path)
            return "success", result, "资源池处理成功"
        except Exception as e:
            error_msg = f"资源池处理失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
        finally:
            # 确保引擎释放回资源池
            pool.release_engine(engine)
    # ======================== 资源池处理方法结束 ========================
    
    # ======================== 新增：批量文档处理方法 ========================
    @performance_counter
    def batch_process_documents(self, file_paths: List[str],
                               process_func: Callable,
                               use_multiprocessing: bool = False,
                               batch_size: int = 5) -> Tuple[str, List[Any], str]:
        """
        批量处理多个Word文档，支持并行处理
        适用于批量格式修改、内容提取等场景
        :param file_paths: 文件路径列表
        :param process_func: 处理函数，接收文件路径返回处理结果
        :param use_multiprocessing: 是否使用多进程
        :param batch_size: 批处理大小
        :return: (状态, 结果列表, 提示信息)
        """
        try:
            processor = BatchProcessor(use_multiprocessing=use_multiprocessing)
            results = processor.process_files(file_paths, process_func, batch_size)
            
            # 统计处理结果
            success_count = sum(1 for r in results if r is not None)
            result_msg = f"批量处理完成，成功{success_count}/{len(file_paths)}个文档"
            
            return "success", results, result_msg
            
        except Exception as e:
            error_msg = f"批量处理Word文档失败：{str(e)}"
            logging.error(error_msg)
            return "error", [], error_msg
    # ======================== 批量文档处理方法结束 ========================
    
    # ======================== 新增：内存批量格式修改方法 ========================
    @performance_counter
    def batch_modify_format_in_memory(self, file_path: str, 
                                     format_changes: Dict[str, Any]) -> Tuple[str, str, str]:
        """
        在内存中批量修改Word文档格式，最后一次性保存
        避免频繁保存操作，提升批量格式修改性能
        :param file_path: 输入Word路径
        :param format_changes: 格式修改配置
        :return: (状态, 新文件路径, 提示信息)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg
            
            output_path = file_path  # 直接覆盖原文件
            
            # 加载文档到内存
            doc = Document(file_path)
            
            # 批量修改段落格式
            if 'paragraph_formats' in format_changes:
                para_formats = format_changes['paragraph_formats']
                for para in doc.paragraphs:
                    for run in para.runs:
                        # 应用字体格式
                        if 'font_name' in para_formats:
                            run.font.name = para_formats['font_name']
                            run.font.element.rPr.rFonts.set(qn('w:eastAsia'), para_formats['font_name'])
                        if 'font_size' in para_formats:
                            run.font.size = Pt(para_formats['font_size'])
                        if 'font_bold' in para_formats:
                            run.font.bold = para_formats['font_bold']
                        if 'font_color' in para_formats:
                            color = para_formats['font_color']
                            if color.startswith("#"):
                                color = color[1:]
                            color_r = int(color[0:2], 16)
                            color_g = int(color[2:4], 16)
                            color_b = int(color[4:6], 16)
                            run.font.color.rgb = RGBColor(color_r, color_g, color_b)
                    
                    # 应用段落格式
                    if 'alignment' in para_formats:
                        align_map = {
                            "left": WD_PARAGRAPH_ALIGNMENT.LEFT,
                            "center": WD_PARAGRAPH_ALIGNMENT.CENTER,
                            "right": WD_PARAGRAPH_ALIGNMENT.RIGHT,
                            "justify": WD_PARAGRAPH_ALIGNMENT.JUSTIFY
                        }
                        para.alignment = align_map.get(para_formats['alignment'], WD_PARAGRAPH_ALIGNMENT.LEFT)
                    
                    if 'line_spacing' in para_formats:
                        para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
                        para.paragraph_format.line_spacing = para_formats['line_spacing']
            
            # 批量修改表格格式
            if 'table_formats' in format_changes and format_changes.get('apply_to_tables', True):
                table_formats = format_changes['table_formats']
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            # 应用单元格格式
                            for para in cell.paragraphs:
                                for run in para.runs:
                                    if 'font_name' in table_formats:
                                        run.font.name = table_formats['font_name']
                                        run.font.element.rPr.rFonts.set(qn('w:eastAsia'), table_formats['font_name'])
                                    if 'font_size' in table_formats:
                                        run.font.size = Pt(table_formats['font_size'])
                            
                            # 单元格对齐
                            if 'cell_alignment' in table_formats:
                                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            
            # 一次性保存
            doc.save(output_path)
            
            result_msg = "内存批量格式修改完成"
            logging.info(result_msg)
            return "success", output_path, result_msg
            
        except Exception as e:
            error_msg = f"内存批量格式修改失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 内存批量格式修改方法结束 ========================
    
    # ======================== 新增：快速内容提取方法 ========================
    @performance_counter
    def extract_content_fast(self, file_path: str, 
                           extract_type: str = "text") -> Tuple[str, Any, str]:
        """
        快速提取Word文档内容，优化读取性能
        支持文本提取、段落统计、表格数据提取
        :param file_path: Word文件路径
        :param extract_type: 提取类型（text/paragraphs/tables）
        :return: (状态, 提取内容, 提示信息)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", None, error_msg
            
            # 使用缓存检查
            cache_key = f"{file_path}_{extract_type}"
            if perf_config.caching_enabled:
                from .common_utils import MemoryCache
                cache = MemoryCache()
                cached_result = cache.get(cache_key)
                if cached_result is not None:
                    return "success", cached_result, "从缓存获取内容"
            
            doc = Document(file_path)
            
            if extract_type == "text":
                # 快速提取所有文本
                full_text = "\n".join([para.text for para in doc.paragraphs if para.text.strip()])
                result = full_text
                
            elif extract_type == "paragraphs":
                # 提取段落信息
                paragraphs = []
                for i, para in enumerate(doc.paragraphs, 1):
                    if para.text.strip():
                        paragraphs.append({
                            'index': i,
                            'text': para.text,
                            'style': para.style.name if para.style else 'Normal'
                        })
                result = paragraphs
                
            elif extract_type == "tables":
                # 提取表格数据
                tables_data = []
                for table_idx, table in enumerate(doc.tables):
                    table_data = []
                    for row_idx, row in enumerate(table.rows):
                        row_data = []
                        for cell_idx, cell in enumerate(row.cells):
                            text = cell.text.strip()
                            # 清理格式符号
                            text = text.replace('\n', ' ').replace('\t', ' ')
                            row_data.append(text)
                        table_data.append(row_data)
                    tables_data.append(table_data)
                result = tables_data
                
            else:
                return "error", None, f"不支持的提取类型：{extract_type}"
            
            # 保存到缓存
            if perf_config.caching_enabled:
                from .common_utils import MemoryCache
                cache = MemoryCache()
                cache.set(cache_key, result, ttl=300)  # 缓存5分钟
            
            return "success", result, f"内容提取完成，类型：{extract_type}"
            
        except Exception as e:
            error_msg = f"内容提取失败：{str(e)}"
            logging.error(error_msg)
            return "error", None, error_msg
    # ======================== 快速内容提取方法结束 ========================

    # ======================== 新增：插入图片方法 ========================
    def insert_image(self, file_path: str, image_path: str,
                     after_text: Optional[str] = None,
                     width: Optional[float] = None) -> Tuple[str, str, str]:
        """
        向Word文档插入图片
        :param file_path: Word文件路径
        :param image_path: 图片文件路径（支持 .png/.jpg/.jpeg/.bmp/.gif）
        :param after_text: 在指定文本后插入图片（None则插入到文档末尾）
        :param width: 图片宽度（英寸，None则自动适应页面宽度，最大6.5英寸）
        :return: (状态, 新文件路径, 提示信息)

        示例：
            status, result_path, msg = word_engine.insert_image(
                "report.docx", "chart.png", after_text="数据汇总"
            )
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            if not os.path.exists(image_path):
                return "error", "", f"图片文件不存在：{image_path}"

            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)

            from docx.shared import Inches as DocxInches

            # 计算图片宽度
            img_width = DocxInches(width) if width else DocxInches(5.5)

            if after_text:
                # 在指定文本后的段落之后插入图片
                inserted = False
                for idx, para in enumerate(doc.paragraphs):
                    if after_text in para.text:
                        # 在该段落后插入一个新段落，然后添加图片
                        new_para = para.insert_paragraph_before("")
                        run = new_para.add_run()
                        run.add_picture(str(image_path), width=img_width)
                        inserted = True
                        break
                if not inserted:
                    return "error", "", f"未找到锚点文本：{after_text}"
            else:
                # 插入到文档末尾
                doc.add_picture(str(image_path), width=img_width)

            doc.save(output_path)
            result_msg = f"图片插入完成，图片：{os.path.basename(image_path)}"
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg

        except Exception as e:
            error_msg = f"插入图片失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 插入图片方法结束 ========================

    # ======================== 新增：设置页眉页脚方法 ========================
    def set_header_footer(self, file_path: str,
                          header_text: str = "",
                          footer_text: str = "",
                          font_name: str = "微软雅黑",
                          font_size: int = 9,
                          alignment: str = "center") -> Tuple[str, str, str]:
        """
        设置Word文档的页眉和页脚
        :param file_path: Word文件路径
        :param header_text: 页眉文本（空字符串表示不设置页眉）
        :param footer_text: 页脚文本（空字符串表示不设置页脚）
                            支持特殊占位符：{page} 自动插入页码
        :param font_name: 字体名称
        :param font_size: 字号（磅）
        :param alignment: 对齐方式（left/center/right），默认居中
        :return: (状态, 新文件路径, 提示信息)

        示例：
            status, result_path, msg = word_engine.set_header_footer(
                "report.docx", header_text="智能办公系统", footer_text="第{page}页"
            )
        """
        from docx.oxml.ns import qn as docx_qn
        from docx.oxml import OxmlElement

        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            output_path = file_path  # 页眉页脚直接覆盖原文件
            doc = Document(file_path)

            def _set_run_font(run):
                """设置 run 的字体格式"""
                run.font.name = font_name
                run.font.size = Pt(font_size)
                run.font.color.rgb = RGBColor(128, 128, 128)
                run.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

            def _add_page_number(paragraph):
                """在段落中插入 PAGE 域代码（自动页码）"""
                # fldChar begin
                run_begin = paragraph.add_run()
                fld_begin = OxmlElement('w:fldChar')
                fld_begin.set(docx_qn('w:fldCharType'), 'begin')
                run_begin._r.append(fld_begin)
                # instrText
                run_instr = paragraph.add_run()
                instr = OxmlElement('w:instrText')
                instr.set(docx_qn('xml:space'), 'preserve')
                instr.text = ' PAGE '
                run_instr._r.append(instr)
                # fldChar end
                run_end = paragraph.add_run()
                fld_end = OxmlElement('w:fldChar')
                fld_end.set(docx_qn('w:fldCharType'), 'end')
                run_end._r.append(fld_end)

            # 对齐方式映射（与batch_modify_format保持一致）
            _hf_align_map = {
                "left": WD_PARAGRAPH_ALIGNMENT.LEFT,
                "center": WD_PARAGRAPH_ALIGNMENT.CENTER,
                "right": WD_PARAGRAPH_ALIGNMENT.RIGHT,
                "justify": WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
                "两端对齐": WD_PARAGRAPH_ALIGNMENT.JUSTIFY,
                "居中": WD_PARAGRAPH_ALIGNMENT.CENTER,
                "右对齐": WD_PARAGRAPH_ALIGNMENT.RIGHT,
                "左对齐": WD_PARAGRAPH_ALIGNMENT.LEFT,
            }
            _hf_alignment_enum = _hf_align_map.get(alignment, WD_PARAGRAPH_ALIGNMENT.CENTER)

            # 遍历所有节（section），设置页眉页脚
            for section in doc.sections:
                # 设置页眉
                if header_text:
                    header = section.header
                    for para in header.paragraphs:
                        para.clear()
                    if not header.paragraphs:
                        header.add_paragraph()
                    hp = header.paragraphs[0]
                    hp.alignment = _hf_alignment_enum
                    run = hp.add_run(header_text)
                    _set_run_font(run)

                # 设置页脚
                if footer_text:
                    footer = section.footer
                    for para in footer.paragraphs:
                        para.clear()
                    if not footer.paragraphs:
                        footer.add_paragraph()
                    fp = footer.paragraphs[0]
                    fp.alignment = _hf_alignment_enum

                    if "{page}" in footer_text:
                        parts = footer_text.split("{page}")
                        if parts[0]:
                            run_before = fp.add_run(parts[0])
                            _set_run_font(run_before)
                        _add_page_number(fp)
                        if len(parts) > 1 and parts[1]:
                            run_after = fp.add_run(parts[1])
                            _set_run_font(run_after)
                    else:
                        run = fp.add_run(footer_text)
                        _set_run_font(run)

            doc.save(output_path)
            result_msg = f"页眉页脚设置完成"
            if header_text:
                result_msg += f"，页眉：{header_text}"
            if footer_text:
                result_msg += f"，页脚：{footer_text}"
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg

        except Exception as e:
            error_msg = f"页眉页脚设置失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 页眉页脚方法结束 ========================

    # ======================== 新增：页码设置方法 ========================
    def set_page_numbers(self, file_path: str,
                         number_format: str = "arabic",
                         font_name: str = "Times New Roman",
                         font_size_pt: float = 9.0,
                         alignment: str = "CENTER",
                         start_value: int = 1,
                         section_index: int = None,
                         target_region: str = None) -> Tuple[str, str, str]:
        """
        设置 Word 文档的页码格式和样式。

        通过 win32com COM 接口操作 Word 的 Section.PageNumbers 和 Footer，
        支持阿拉伯数字(1 2 3) / 罗马数字(I II III) 等多种页码格式，
        并可自定义字体、字号和对齐方式。
        
        【v2 增强】支持 target_region 按内容关键词精准定位目标节：
          - "摘要" → 找到包含"摘要"/"Abstract"文本的节
          - "正文" → 找到包含"第1章"/"绪论"等正文章节的节
          - 未指定或找不到 → 操作所有节

        :param file_path:      Word 文件路径
        :param number_format:  页码格式，可选：
                                "arabic"   - 阿拉伯数字 (1 2 3 ...)
                                "roman"     - 大写罗马数字 (I II III ...)
                                "roman_lower"- 小写罗马数字 (i ii iii ...)
                                "chinese"   - 中文数字 (一 二 三 ...)
                                默认 "arabic"
        :param font_name:      页码字体名称（默认 Times New Roman）
        :param font_size_pt:   页码字号/磅（默认 9.0，约小五号）
        :param alignment:      对齐方式："LEFT"/"CENTER"/"RIGHT"，默认居中
        :param start_value:    起始页码值（默认 1）
        :param section_index:  目标节索引（1-based），None 表示按 target_region 或所有节
        :param target_region:  目标区域关键词（"摘要"/"目录"/"正文"/"附录"等），
                               按内容自动匹配对应section，其余不动
        :return: (状态, 文件路径, 提示信息)

        示例:
            # 摘要部分用罗马数字页码（只改摘要，不动其他区域）
            status, path, msg = engine.set_page_numbers(
                "thesis.docx", number_format="roman", font_name="Times New Roman",
                font_size_pt=9, alignment="CENTER", target_region="摘要")
        """
        try:
            import win32com.client
            import pythoncom
            pythoncom.CoInitialize()

            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0

            # Word 常量
            _WD_ALIGN_PARAGRAPH = {
                "LEFT": 0,
                "CENTER": 1,
                "RIGHT": 2,
            }
            _WD_PAGE_NUMBER_STYLE = {
                "arabic": 0,         # wdPageNumberStyleArabic
                "roman_upper": 1,    # wdPageNumberStyleUppercaseRoman
                "roman": 1,          # alias for uppercase roman
                "roman_lower": 2,    # wdPageNumberStyleLowercaseRoman
                "i_ii_iii": 2,       # alias for lowercase roman
                "chinese": 36,       # wdPageNumberStyleChineseCountingThousand
            }

            _style_code = _WD_PAGE_NUMBER_STYLE.get(number_format, 0)
            if _style_code not in range(-3, 35):
                logging.warning(
                    f"\u9875\u7801\u683c\u5f0f '{number_format}' \u65e0\u6548\uff0c\u56de\u9000\u9ed8\u8ba4 arabic")
                _style_code = 0

            abs_path = os.path.abspath(file_path)
            doc = word.Documents.Open(abs_path)

            try:
                # 【v3】target_region 精准定位：按每个section的实际范围文本匹配
                # 关键修复1: Word的 sec.Range 返回的是"从该节到文档末尾"的全部文本，
                #   必须手动截取到下一节分节符位置，才能精准匹配区域
                # 关键修复2: 使用"标题优先+排他"策略：
                #   - "摘要"只匹配以"摘"字开头的section（排除目录中的条目引用）
                #   - "正文"只匹配以章节号开头的section
                #   - 通过 _section_header() 提取每个section的第一行有效文本作为标识
                _sections_to_process = []
                if target_region:
                    import re as _re
                    
                    def _get_section_header(sec_obj, sec_idx, doc_obj):
                        """提取 section 的'特征标题'——取第一个非空段落的前30字符"""
                        sec_start = sec_obj.Range.Start
                        if sec_idx < doc_obj.Sections.Count:
                            sec_end = doc_obj.Sections(sec_idx + 1).Range.Start
                        else:
                            sec_end = sec_obj.Range.End
                        text = (doc_obj.Range(sec_start, sec_end).Text or "").lstrip('\r\n')
                        # 取第一行（到第一个\r\n为止）
                        first_line = text.split('\r')[0][:60] if text else ""
                        return first_line, text[:500]  # 返回(首行, 前500字符)
                    
                    # 区域匹配规则：(匹配函数, 描述)
                    def _match_abstract(header, prefix_text):
                        """摘要: 首行必须以'摘'开头（排除目录中的条目引用）
                        
                        关键区别：
                        - 摘要section的首行 = '摘  要' 或 'Abstract'（标题本身）
                        - 目录section的首行 = '目  录'（虽然内容中有'摘 要'条目，但首行不是摘要）
                        """
                        h = header.strip()
                        # 首行直接以'摘'开头 → 确定是摘要section
                        if h.startswith('摘'):
                            return True
                        # 首行是 Abstract/ABSTRACT → 也是摘要section
                        if h in ('Abstract', 'ABSTRACT', 'abstract'):
                            return True
                        return False
                    
                    def _match_toc(header, prefix_text):
                        """目录: 首行含'目'和'录'"""
                        h = header.strip()
                        return ('目' in h and '录' in h) or 'Table of Contents' in h
                    
                    def _match_body(header, prefix_text):
                        """正文: 首行含'第'+'章'或'一、'+('绪论'|'引言')等章节标题"""
                        import re as _re_inner
                        h = header.strip()
                        patterns = [
                            r'^[一二三四五六七八九十]、',    # 一、二、三...
                            r'^第[一二三四五六七八九十\d]+章',   # 第1章 第一章
                            r'^\d+\s*[\.．]\s*\S',              # 1. xxx
                        ]
                        for pat in patterns:
                            if _re_inner.search(pat, h):
                                return True
                        # 也匹配 "绪论"/"引言" 作为首行
                        if h in ('绪论', '引言'):
                            return True
                        return False
                    
                    def _match_ack(header, prefix_text):
                        """致谢: 首行含'致谢'"""
                        return '致谢' in header or 'Acknowledgement' in header
                    
                    def _match_appendix(header, prefix_text):
                        """附录: 首行含'附录'"""
                        return '附录' in header or 'Appendix' in header
                    
                    def _match_cover(header, prefix_text):
                        """封面: 含学号/姓名等字段（封面特征词）"""
                        h = header.strip()
                        return ('学' in h and '号' in h) or ('姓' in h and '名' in h) or '指导教师' in h
                    
                    _matchers = {
                        '摘要': _match_abstract,
                        '目录': _match_toc,
                        '正文': _match_body,
                        '致谢': _match_ack,
                        '附录': _match_appendix,
                        '封面': _match_cover,
                    }
                    
                    _matcher_fn = _matchers.get(target_region, None)
                    
                    for _si in range(1, doc.Sections.Count + 1):
                        _sec = doc.Sections(_si)
                        _header, _prefix = _get_section_header(_sec, _si, doc)
                        
                        if _matcher_fn:
                            if _matcher_fn(_header, _prefix):
                                _sections_to_process.append((_si, _sec))
                                logging.info(
                                    "  target_region='%s' 匹配 Section%d (header='%s')" %
                                    (target_region, _si, _header[:30]))
                        else:
                            # 无专用匹配器：回退到全文搜索
                            if target_region in (doc.Range(_sec.Range.Start,
                                doc.Sections(_si + 1).Range.Start if _si < doc.Sections.Count else _sec.Range.End).Text or ""):
                                _sections_to_process.append((_si, _sec))
                                logging.info(
                                    f"  target_region='{target_region}' [fallback] 匹配 Section{_si}")
                    
                    if not _sections_to_process:
                        logging.warning(
                            f"  未找到包含 '{target_region}' 的section，回退到第1节")
                        if doc.Sections.Count >= 1:
                            _sections_to_process.append((1, doc.Sections(1)))
                elif section_index is not None and 1 <= section_index <= doc.Sections.Count:
                    _sections_to_process.append((section_index, doc.Sections(section_index)))
                else:
                    for _si in range(1, doc.Sections.Count + 1):
                        _sections_to_process.append((_si, doc.Sections(_si)))

                # wdPageNumberAlignment
                _WD_PN_ALIGN = {"LEFT": 0, "CENTER": 1, "RIGHT": 2}

                # 【关键】记录目标section索引集合
                _target_sec_indices = {s[0] for s in _sections_to_process}

                # ══════════════════════════════════════════════
                # 【Phase 0 — 预隔离】在操作目标节之前，先切断所有非目标节的链接
                # 并清除它们可能存在的残留页码（之前运行留下的污染）
                # ══════════════════════════════════════════════
                if target_region and _target_sec_indices:
                    for _si in range(1, doc.Sections.Count + 1):
                        if _si in _target_sec_indices:
                            continue
                        try:
                            _sec_footer = doc.Sections(_si).Footers(1)
                            # ① 切断链接：防止后续目标节操作级联传播过来
                            _was_linked = _sec_footer.LinkToPrevious
                            if _was_linked:
                                _sec_footer.LinkToPrevious = False
                                logging.info(
                                    f"  [预隔离] 切断 Section{_si} 的 "
                                    f"Footer.LinkToPrevious")
                            # 注意：只切断链接，不清除非目标节的页脚内容
                            # 以保留其他区域（如摘要罗马数字）之前设置的页码
                        except Exception as _iso_e:
                            logging.debug(f"  [预隔离] Section{_si}: {_iso_e}")

                # ══════════════════════════════════════════════
                # 【Phase 1】处理目标section（此时非目标节已被物理隔离）
                # ══════════════════════════════════════════════
                _processed_count = 0
                for _sec_idx, _sec in _sections_to_process:
                    try:
                        sec_footers = _sec.Footers(1)  # wdHeaderFooterPrimary

                        # ── 步骤1：确保页脚已启用 + 解除与前节链接 ──
                        try:
                            sec_footers.LinkToPrevious = False
                        except Exception as _ltp_err:
                            logging.debug(f"  节{_sec_idx}: LinkToPrevious: {_ltp_err}")
                        if not sec_footers.Exists:
                            logging.info(f"  节{_sec_idx}: 页脚已激活")

                        # ── 步骤2：清除页脚现有域和文本（防止重复页码） ──
                        try:
                            # 2a. 先清除所有现有 PAGE 域
                            _fld_count = sec_footers.Range.Fields.Count
                            for _fi in range(_fld_count, 0, -1):
                                try:
                                    sec_footers.Range.Fields(_fi).Delete()
                                except Exception:
                                    pass
                            # 2b. 用 Select + TypeBackspace 方式清空文字（比 Range.Delete 更稳定）
                            try:
                                _footer_rng = sec_footers.Range
                                # 收缩到起点，选择到终点-1（排除段落标记）
                                _start = _footer_rng.Start
                                _end = _footer_rng.End - 1  # 末尾-1 跳过段落终止符
                                if _end > _start:
                                    _clr_rng = doc.Range(_start, _end)
                                    _clr_rng.Text = ""
                            except Exception:
                                pass  # 清除失败不影响后续插入
                        except Exception as _clr_err:
                            logging.debug(f"  节{_sec_idx}: 清除页脚时出错（忽略）: {_clr_err}")

                        # ── 步骤3：用 PageNumbers.Add() 插入页码（最可靠方式）──
                        # 这会自动激活页脚并插入 PAGE 域，无需手动操作 Fields
                        _align_val = _WD_PN_ALIGN.get((alignment or "CENTER").upper(), 1)
                        try:
                            _pn = sec_footers.PageNumbers.Add(
                                PageNumberAlignment=_align_val,
                                FirstPage=True
                            )
                            logging.info(f"  节{_sec_idx}: PageNumbers.Add() 成功")
                        except Exception as _pna_err:
                            # 降级：直接在 Range 中插入 PAGE 域
                            logging.warning(f"  节{_sec_idx}: PageNumbers.Add() 失败({_pna_err})，降级到 Fields.Add")
                            try:
                                _footer_rng2 = sec_footers.Range
                                _footer_rng2.Collapse(1)  # 折叠到起始位置
                                word.Fields.Add(
                                    Range=_footer_rng2,
                                    Type=-1,
                                    Text="PAGE",
                                    PreserveFormatting=False)
                            except Exception as _fa_err:
                                logging.warning(f"  节{_sec_idx}: Fields.Add 也失败: {_fa_err}")

                        # ── 步骤4：设置字体和对齐方式 ──
                        try:
                            _fmt_rng = sec_footers.Range
                            _fmt_rng.Font.Name = font_name or "Times New Roman"
                            try:
                                _fmt_rng.Font.NameFarEast = font_name or "Times New Roman"
                            except Exception:
                                pass
                            _fmt_rng.Font.Size = font_size_pt or 9.0
                            _fmt_rng.ParagraphFormat.Alignment = _align_val
                        except Exception as _fmt_err:
                            logging.warning(f"  节{_sec_idx}: 字体/对齐设置失败（忽略）: {_fmt_err}")

                        # ── 步骤5：设置数字格式（罗马/阿拉伯）和起始值 ──
                        try:
                            _pn_obj = sec_footers.PageNumbers
                            _pn_obj.NumberStyle = _style_code
                            _pn_obj.RestartNumberingAtSection = True
                            _pn_obj.StartingNumber = start_value or 1
                        except Exception as _ns_err:
                            logging.warning(f"  节{_sec_idx}: NumberStyle 设置失败（忽略）: {_ns_err}")

                        _processed_count += 1
                        logging.info(
                            f"  节{_sec_idx}: 页码已设置({number_format}, {font_name}, {font_size_pt}pt)")
                    except Exception as _sec_err:
                        logging.warning(f"  节处理异常(节{_sec_idx}): {_sec_err}")

                doc.Save()
                _region_info = f"，目标区域={target_region}" if target_region else ""
                result_msg = (
                    f"\u9875\u7801\u8bbe\u7f6e\u5b8c\u6210\uff0c\u683c\u5f0f={number_format}{_region_info}\uff0c"
                    f"\u5b57\u4f53={font_name}\uff0c\u53f7={font_size_pt}pt\uff0c"
                    f"\u5bf9\u9f50={alignment}\uff0c\u5df2\u5904\u7406{_processed_count}\u8282")
                logging.info(f"{result_msg}\uff0c\u8f93\u51fa\u6587\u4ef6\uff1a{file_path}")
                return "success", file_path, result_msg

            except Exception as inner_err:
                error_msg = f"\u9875\u7801\u8bbe\u7f6e\u5931\u8d25\uff1a{str(inner_err)}"
                logging.error(error_msg)
                return "error", "", error_msg
            finally:
                doc.Close(SaveChanges=False)
                word.Quit()
        except Exception as e:
            error_msg = f"\u9875\u7801\u8bbe\u7f6e COM \u521d\u59cb\u5316\u5931\u8d25: {str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
        finally:
            import pythoncom
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    # ======================== 页码设置方法结束 ========================

    # ======================== 新增：生成目录方法 ========================
    def generate_toc(self, file_path: str,
                     toc_title: str = "\u76ee\u5f55",
                     max_level: int = 3,
                     toc_font_name: str = None,
                     toc_font_size_pt: int = 16,
                     toc_bold: bool = True,
                     at_content_start: bool = False) -> Tuple[str, str, str]:
        """
        在Word文档中插入自动目录
        优先使用 win32com（Word COM）生成带真实页码的完整目录；
        若 win32com 不可用则降级为 python-docx 域代码方案（需用户手动 F9 刷新）
        :param file_path: Word文件路径
        :param toc_title: 目录标题（默认"目录"）
        :param max_level: 目录最大级别（1-9，默认3级）
        :param toc_font_name: 目录标题字体名称（默认微软雅黑，None也用默认值）
        :param toc_font_size_pt: 目录标题字号(磅)，默认16磅
        :param toc_bold: 标题是否加粗，默认True
        :param at_content_start: 是否在"内容开头"而非"文档绝对开头"插入目录。
                                默认False（文档绝对开头）。
                                设为True时，会跳过文档的第一个段落（通常是封面页），
                                在其之后插入目录。适用于论文等有独立封面的场景。
        :return: (状态, 新文件路径, 提示信息)

        示例：
            status, result_path, msg = word_engine.generate_toc("report.docx")
            # 在正文内容开头插入（跳过封面）
            status, result_path, msg = word_engine.generate_toc(
                "thesis.docx", at_content_start=True)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            output_path = file_path  # 直接覆盖原文件

            # ===== 策略一：win32com（Word COM）—— 生成带真实页码的完整目录 =====
            try:
                return self._generate_toc_win32com(
                    output_path, toc_title, max_level,
                    toc_font_name or "\u5fae\u8f6f\u96c5\u9ed1",
                    toc_font_size_pt, toc_bold, at_content_start)
            except Exception as e:
                logging.warning(f"win32com 目录生成失败，降级到python-docx方案: {e}")

            # ===== 策略二：python-docx 域代码 —— 需用户F9刷新 =====
            return self._generate_toc_pydocx(
                output_path, toc_title, max_level,
                toc_font_name or "\u5fae\u8f6f\u96c5\u9ed1",
                toc_font_size_pt, toc_bold, at_content_start)

        except Exception as e:
            error_msg = f"\u76ee\u5f55\u751f\u6210\u5931\u8d25\uff1a{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg

    def _generate_toc_win32com(self, file_path: str, toc_title: str,
                                max_level: int,
                                title_font_name: str = "\u5fae\u8f6f\u96c5\u9ed1",
                                title_font_size: int = 16,
                                title_bold: bool = True,
                                at_content_start: bool = False) -> Tuple[str, str, str]:
        """使用 win32com 调用 Word 后台插入真实目录（含渲染后的页码）

        定位策略（v6 —— 基于页眉/页脚节的智能锚点定位）：

          经过 v1~v4 四次迭代验证的结论：
            doc.TablesOfContents.Add(Range=X) 的 Range 参数在 Win32COM 中被完全忽略，
            且其 .Range 属性返回的范围不可预测，导致所有 Cut-Paste/Bookmark 方案均失效。

          本版本彻底放弃 TablesOfContents.Add API，改用：
            Selection.Fields.Add(Type=wdFieldEmpty, Text="TOC ...")
          此 API **严格尊重 Range/Selection 当前位置**，是 Word VBA 中最可靠的域插入方式。

          流程：
            1. 用 Selection 精确定位到目标位置
            2. TypeParagraph 创建空行分隔
            3. TypeText 写入标题文本 → 格式化为 Heading 1
            4. TypeParagraph 换行到新段落
            5. Fields.Add 直接在当前光标处插入 TOC 域代码
            6. field.Update() 渲染出真实页码
            7. 目录末尾加分页符
        """
        import win32com.client
        import pythoncom

        # 【关键】必须在当前线程初始化 COM 库，否则 Dispatch 会报
        #   (-2147221008, '尚未调用 CoInitialize。', None, None)
        # 这在从 exec() 或子线程调用时尤其容易触发
        pythoncom.CoInitialize()

        word = win32com.client.Dispatch("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        # Word 内置常量
        _WD_FIELD_EMPTY = -1   # wdFieldEmpty
        _WD_STORY = 6           # wdStory
        _WD_PAGE_BREAK = 7      # wdPageBreak

        try:
            abs_path = os.path.abspath(file_path)
            doc = word.Documents.Open(abs_path)
            sel = word.Selection

            # ====== 步骤0：幂等保护 —— 检测并删除已有的 TOC 目录块 ======
            # 若文档已有 TOC 域（上次运行插入的），先整块删除，避免重复生成
            try:
                _existing_tocs = doc.TablesOfContents
                if _existing_tocs.Count > 0:
                    # 逆序删除，防止索引错位
                    for _ti in range(_existing_tocs.Count, 0, -1):
                        _toc_range = _existing_tocs(_ti).Range
                        # 扩展范围：向前尝试包含目录标题段落和前导空行
                        _expand_start = _toc_range.Start
                        _rng_before = doc.Range(0, _expand_start)
                        # 向前查找目录标题（Heading 1 样式且文本等于 toc_title）
                        _paras_before = _rng_before.Paragraphs
                        _title_para_rng = None
                        for _pi in range(_paras_before.Count, 0, -1):
                            _p = _paras_before(_pi)
                            _pt = _p.Range.Text.strip().rstrip('\r\n\x07')
                            if _pt == toc_title or _pt == "":
                                _title_para_rng = _p.Range
                            elif _title_para_rng is not None:
                                # 遇到非空非标题行，停止向前扩展
                                break
                        # 扩展删除范围：从标题段落开头到 TOC 域末尾（含分页符段落）
                        _del_start = _title_para_rng.Start if _title_para_rng else _expand_start
                        _del_end = _toc_range.End
                        # 尝试将范围向后扩展，包含紧随的分页符段落
                        try:
                            _after_rng = doc.Range(_del_end, _del_end)
                            _after_rng.MoveEnd(1, 2)  # 向后移动2个字符以捕获换行+分页符
                            _after_text = _after_rng.Text or ""
                            if '\x0c' in _after_text or '\r' in _after_text:
                                _del_end = _after_rng.End
                        except Exception:
                            pass
                        _del_rng = doc.Range(_del_start, _del_end)
                        _del_rng.Delete()
                    logging.info(f"幂等保护：已删除 {_existing_tocs.Count} 个已有 TOC 域")
            except Exception as _toc_del_err:
                logging.warning(f"幂等保护：删除已有TOC时异常（忽略，继续插入）: {_toc_del_err}")

            # ====== 步骤1：用 Selection 精确移动光标到目标位置 ======
            if at_content_start and doc.Paragraphs.Count > 0:
                # 智能定位策略（v7 —— 内容感知定位）：
                #   核心思路：不再依赖节锚点（v6/v6.1的问题：摘要往往在第1节尾部，
                #             而第2节起始位置已经在摘要之后了），而是直接扫描文档前部的
                #             段落文本，识别出第一个"实质性正文内容"，在其前面插入目录。
                #
                #   论文文档典型结构：
                #     [封面] → 标题、作者、日期等短行
                #     [空行/分页符]
                #     [摘要] / [Abstract]  ← 第一个实质内容
                #     [目录]  ← 我们要插入的位置（摘要之前）
                #     [正文] 第1章...
                #
                #   判定规则：
                #     1. 跳过封面段：文本长度<30 且非 Heading 且不含关键词
                #     2. 识别正文起始：包含"摘要/Abstract/第X章/绪论/引言"等关键词，
                #        或是 Heading1/2 样式的有意义的标题
                #     3. 在识别到的第一个正文段落前面插入目录

                _toc_insert_pos = None
                try:
                    # 正文内容的关键词列表（用于快速判定）
                    _CONTENT_KEYWORDS = [
                        "摘要", "abstract", "abstracts",
                        "第1章", "第2章", "第3章", "第4章", "第5章",
                        "第一章", "第二章", "第三章", "第四章", "第五章",
                        "绪论", "引言", "前言", "背景", "概述",
                        "introduction", "chapter",
                        "目录",  # 如果已有"目录"标题，也视为正文起始标记
                    ]

                    _paras = doc.Paragraphs
                    # 只扫描前 N 个段落（避免遍历整个长文档）
                    _SCAN_LIMIT = min(_paras.Count, 30)

                    for _pi in range(1, _SCAN_LIMIT + 1):
                        try:
                            _p = _paras(_pi)
                            _p_text = (_p.Range.Text or "").strip().rstrip('\r\n\x07')
                            _p_start = _p.Range.Start
                            _p_len = len(_p_text)
                            _style_name = ""
                            try:
                                _style_name = _p.Style.NameLocal or ""
                            except Exception:
                                pass
                            logging.info(
                                "v7 %d段: style='%s', text='%s', pos=%d, len=%d"
                                % (_pi, _style_name, _p_text[:40], _p_start, _p_len))
                            if _p_len == 0:
                                continue
                            _is_heading = any(
                                s in _style_name.lower() for s in ["heading", "标题"])
                            # 【Bug修复】关键词匹配前移除空格，避免"摘  要"匹配失败
                            _p_text_no_space = _p_text.replace(" ", "").replace("\t", "")
                            _has_keyword = any(
                                kw in _p_text_no_space.lower() for kw in _CONTENT_KEYWORDS)
                            if _p_len < 30 and not _is_heading and not _has_keyword:
                                continue
                            _is_body_start = False
                            if _has_keyword:
                                _is_body_start = True
                                logging.info("v7 B1: '%s'" % _p_text[:30])
                            elif (_is_heading and ("heading 1" in _style_name.lower()
                                  or "heading 2" in _style_name.lower())):
                                _is_body_start = True
                                logging.info("v7 B2: '%s'" % _p_text[:30])
                            elif _p_len >= 100:
                                _is_body_start = True
                                logging.info("v7 B3: len=%d" % _p_len)
                            if _is_body_start:
                                _toc_insert_pos = _p_start
                                logging.info("v7 定位: 第%d段 pos=%d" % (_pi, _toc_insert_pos))
                                break
                        except Exception as _se:
                            logging.warning("v7 第%d段异常(跳过): %s" % (_pi, _se))
                            continue

                    # 兜底
                    if _toc_insert_pos is None:
                        logging.info("v7 定位兜底：扫描未命中，退回到跳过第1段")
                        _toc_insert_pos = _paras(1).Range.End

                except Exception as _pos_err:
                    logging.warning(f"v7 内容感知定位异常，退回到跳过第1段: {_pos_err}")
                    _toc_insert_pos = doc.Paragraphs(1).Range.End

                sel.SetRange(_toc_insert_pos, _toc_insert_pos)
            else:
                # 文档绝对开头
                sel.HomeKey(_WD_STORY)

            # ====== 步骤1.5：目录页不占页码处理 ======
            # 记录目录插入的起始位置，用于后续定位目录所在的节并隐藏页码
            _toc_block_start = sel.Range.Start

            # ====== 步骤2：空行分隔 ======
            sel.TypeParagraph()

            # ====== 步骤3：写入目录标题并格式化 ======
            _title_start = sel.Range.Start
            sel.TypeText(toc_title)

            # 格式化标题范围
            _title_rng = doc.Range(_title_start, sel.Range.End)
            try:
                _title_rng.Style = doc.Styles("Heading 1")
                _title_rng.Font.Name = title_font_name
                _title_rng.Font.NameFarEast = title_font_name
                _title_rng.Font.Size = title_font_size
                _title_rng.Font.Bold = title_bold
            except Exception:
                pass

            # ====== 步骤4：标题后换行，光标停在新的空段落上 ======
            sel.TypeParagraph()

            # ====== 步骤5：在当前光标处直接插入 TOC 域代码 ======
            # 关键：Fields.Add 使用 Selection 的当前位置作为插入点
            _field_text = f' TOC \\\\o "1-{max_level}" \\\\h \\\\z \\\\u '
            toc_field = sel.Fields.Add(
                Range=sel.Range,
                Type=_WD_FIELD_EMPTY,
                Text=_field_text,
                PreserveFormatting=False
            )

            # ====== 步骤6：更新域以渲染真实的标题列表和页码 ======
            toc_field.Update()

            # ====== 步骤7：目录末尾插入分页符 ======
            # 移动光标到域代码末尾之后
            sel.SetRange(toc_field.Result.End, toc_field.Result.End)
            sel.InsertBreak(_WD_PAGE_BREAK)

            # ====== 步骤8：目录所在节的页脚不显示页码 ======
            # 目录页本身不应该有页码（如"i"、"1"等），只有正文才需要。
            # 通过将目录所在的 Section 的 Footers 页码设置为不显示来实现。
            if at_content_start:
                try:
                    _WD_HEADER_FOOTER_PRIMARY = 1
                    # 目录块的结束位置
                    _toc_block_end = sel.Range.End

                    for _si in range(1, doc.Sections.Count + 1):
                        _sec = doc.Sections(_si)
                        _sec_range = _sec.Range
                        # 判断该节是否与目录块有重叠
                        if (_sec_range.Start <= _toc_block_start
                                and _sec_range.End >= _toc_block_end):
                            # 这个节包含整个目录块，隐藏其主页脚的页码
                            try:
                                _footer = _sec.Footers(_WD_HEADER_FOOTER_PRIMARY)
                                if _footer.Exists:
                                    _footer.PageNumbers.NumberStyle = -2  # wdListNumberStyleNone = 不显示数字
                                    logging.info(f"步骤8：已隐藏第{_si}节（目录所在节）的页脚页码")
                            except Exception:
                                pass
                            break
                    else:
                        # 如果没找到精确匹配的节，尝试用 Range 定位
                        _rng_toc = doc.Range(_toc_block_start, _toc_block_end)
                        try:
                            _toc_sec = _rng_toc.Sections(1)
                            if _toc_sec.Footers(_WD_HEADER_FOOTER_PRIMARY).Exists:
                                _toc_sec.Footers(_WD_HEADER_FOOTER_PRIMARY).PageNumbers.NumberStyle = -2
                                logging.info("步骤8（Range方式）：已隐藏目录所在节的页脚页码")
                        except Exception:
                            logging.warning("步骤8：无法隐藏目录页页码（非致命错误）")
                except Exception as _pn_err:
                    logging.warning(f"步骤8：隐藏目录页页码异常: {_pn_err}")

            # 保存并关闭
            doc.Save()
            doc.Close(SaveChanges=False)

            loc_desc = "\u5185\u5bb9\u5f00\u5934" if at_content_start else "\u6587\u6863\u5f00\u5934"
            result_msg = (
                f"\u76ee\u5f55\u751f\u6210\u5b8c\u6210\uff08\u5df2\u542b\u771f\u5b9e\u9875\u7801\uff09\uff0c"
                f"\u4f4d\u7f6e\uff1a{loc_desc}\uff0c"
                f"\u6807\u9898\uff1a{toc_title}\uff0c\u7ea7\u522b\uff1a{max_level}\u7ea7")
            logging.info(f"{result_msg}\uff0c\u8f93\u51fa\u6587\u4ef6\uff1a{file_path}")
            return "success", file_path, result_msg

        finally:
            word.Quit()
            import pythoncom
            pythoncom.CoUninitialize()

    def _generate_toc_pydocx(self, file_path: str, toc_title: str,
                              max_level: int,
                              title_font_name: str = "\u5fae\u8f6f\u96c5\u9ed1",
                              title_font_size: int = 16,
                              title_bold: bool = True,
                              at_content_start: bool = False) -> Tuple[str, str, str]:
        """降级方案：使用 python-docx 插入 TOC 域代码，用户需在 Word 中按 F9 刷新"""
        doc = Document(file_path)

        from docx.oxml.ns import qn as docx_qn
        from docx.oxml import OxmlElement

        # 确定插入位置
        if at_content_start and len(doc.paragraphs) > 1:
            # 内容开头：跳过第一个段落（封面页），在其后插入目录
            anchor_idx = 1  # 第二个段落位置（索引1）
        else:
            # 文档绝对开头
            anchor_idx = 0

        # 在锚点段落之前插入目录标题
        toc_heading = doc.paragraphs[anchor_idx].insert_paragraph_before("")
        toc_heading.style = doc.styles['Heading 1']
        run = toc_heading.add_run(toc_title)
        run.font.name = title_font_name
        run.font.size = Pt(title_font_size)
        run.font.bold = title_bold
        run.element.rPr.rFonts.set(qn('w:eastAsia'), title_font_name)

        # 插入目录段落（域代码容器）—— 在标题之后
        # insert_paragraph_before 后，原 anchor_idx 处的段落后移了一位
        toc_para = doc.paragraphs[anchor_idx + 1].insert_paragraph_before("")
        toc_para.alignment = WD_PARAGRAPH_ALIGNMENT.LEFT

        # 构建 TOC 域代码结构
        r1 = toc_para.add_run()
        fc_begin = OxmlElement('w:fldChar')
        fc_begin.set(docx_qn('w:fldCharType'), 'begin')
        r1._element.append(fc_begin)

        r2 = toc_para.add_run()
        it = OxmlElement('w:instrText')
        it.set(docx_qn('xml:space'), 'preserve')
        it.text = f' TOC \\\\o "1-{max_level}" \\\\h \\\\z \\\\u '
        r2._element.append(it)

        r3 = toc_para.add_run()
        fc_sep = OxmlElement('w:fldChar')
        fc_sep.set(docx_qn('w:fldCharType'), 'separate')
        r3._element.append(fc_sep)

        # 占位提示文本
        r4 = toc_para.add_run("\uff08\u8bf7\u5728Word\u4e2d\u6309Ctrl+A\u5168\u9009\u540e\u6309F9\u5237\u65b0\u76ee\u5f55\uff09")
        r4.font.color.rgb = RGBColor(128, 128, 128)
        r4.font.size = Pt(10)
        r4.font.italic = True

        r5 = toc_para.add_run()
        fc_end = OxmlElement('w:fldChar')
        fc_end.set(docx_qn('w:fldCharType'), 'end')
        r5._element.append(fc_end)

        # 分页符让目录独占一页
        from docx.enum.text import WD_BREAK
        pb_para = doc.paragraphs[anchor_idx + 2].insert_paragraph_before("")
        pb_para.add_run().add_break(WD_BREAK.PAGE)

        doc.save(file_path)
        loc_desc = "\u5185\u5bb9\u5f00\u5934" if at_content_start else "\u6587\u6863\u5f00\u5934"
        result_msg = (
            f"\u76ee\u5f55\u751f\u6210\u5b8c\u6210\uff08\u57df\u4ee3\u7801\u6a21\u5f0f\uff0c\u9700F9\u5237\u65b0\uff09\uff0c"
            f"\u4f4d\u7f6e\uff1a{loc_desc}\uff0c"
            f"\u6807\u9898\uff1a{toc_title}\uff0c\u7ea7\u522b\uff1a{max_level}\u7ea7")
        logging.info(f"{result_msg}\uff0c\u8f93\u51fa\u6587\u4ef6\uff1a{file_path}")
        return "success", file_path, result_msg
    # ======================== 生成目录方法结束 ========================

    # ======================== 删除首页页眉页脚方法（v2增强版）========================
    def remove_first_page_header_footer(self, file_path: str,
                                        adjust_start_number: bool = False,
                                        target_section_index: int = 0) -> Tuple[str, str, str]:
        """
        删除文档首页（或目录页）的页眉页脚（v2增强：只操作目标section + 可选页码调整）
        
        核心逻辑：
          1. 只对 target_section_index 对应的section启用"首页不同"
          2. 清除该section的first_page_header和first_page_footer内容
          3. 可选：将该section的起始页码-1以补偿首页无编号
        
        :param file_path: Word文件路径
        :param adjust_start_number: 是否将后续页码前移1位补偿（默认False）
                                    设为True时，会将目标section的起始页码减1，
                                    用于"删除首页后正文从1开始编"的场景
        :param target_section_index: 目标section索引（默认0=第一个section）。
                                      论文场景中，首页通常属于Section 0（摘要/前置部分）
        :return: (状态, 新文件路径, 提示信息)

        示例：
            # 基本用法：删除首页页眉页脚
            word_engine.remove_first_page_header_footer("thesis.docx")
            # 高级用法：删除首页 + 页码补偿（后续从1开始）
            word_engine.remove_first_page_header_footer("thesis.docx",
                                                         adjust_start_number=True,
                                                         target_section_index=0)
        """
        from docx.oxml.ns import qn as docx_qn
        from docx.oxml import OxmlElement

        # 【Bug修复】将内部函数定义移到try块之前，避免作用域问题
        def _clear_header_footer_xml(header_footer_obj):
            """彻底清除页眉/页脚的XML内容（比para.clear()更彻底）

            python-docx 的 .clear() 只清除段落文本但保留空段落和格式，
            此函数直接移除所有子元素确保完全干净。
            """
            try:
                body = header_footer_obj._element
                for child in list(body):
                    body.remove(child)
            except Exception:
                pass

        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)

            sections = list(doc.sections)
            total_sections = len(sections)

            if target_section_index < 0 or target_section_index >= total_sections:
                return ("error", "",
                        f"目标section索引{target_section_index}超出范围(共{total_sections}个section)")

            # 【关键】只对目标section操作，不是所有section！
            target_sec = sections[target_section_index]
            target_sec.different_first_page_header_footer = True

            # 清空首页页眉（彻底清除XML内容，而非仅清段落文本）
            first_header = target_sec.first_page_header
            _clear_header_footer_xml(first_header)

            # 清空首页页脚
            first_footer = target_sec.first_page_footer
            _clear_header_footer_xml(first_footer)

            # 【可选】页码调整：将目标section的起始页码减1
            if adjust_start_number:
                sect_pr = target_sec._sectPr
                pg_num_type = sect_pr.find(docx_qn('w:pgNumType'))
                if pg_num_type is None:
                    pg_num_type = OxmlElement('w:pgNumType')
                    sect_pr.append(pg_num_type)
                current_start = int(pg_num_type.get(docx_qn('w:start'), '0'))
                new_start = max(0, current_start - 1)
                if new_start != current_start:
                    pg_num_type.set(docx_qn('w:start'), str(new_start))
                    logging.info(
                        f"Section {target_section_index}: 页码起始值 "
                        f"{current_start or '默认'} → {new_start}"
                    )

            doc.save(output_path)
            adj_info = "，已将后续页码前移1位" if adjust_start_number else ""
            result_msg = (
                f"已删除Section {target_section_index + 1}的首页页眉页脚"
                f"（仅该section启用首页不同页眉页脚{adj_info}），输出文件：{output_path}"
            )
            logging.info(result_msg)
            return "success", output_path, result_msg

        except Exception as e:
            error_msg = f"删除首页页眉页脚失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg

    # ======================== 删除首页页眉页脚方法结束 ========================

    # ======================== 新增：设置页边距方法 ========================
    def set_page_margins(self, file_path: str,
                        top: float = 2.54,
                        bottom: float = 2.54,
                        left: float = 3.17,
                        right: float = 3.17) -> Tuple[str, str, str]:
        """
        设置Word文档的页边距（单位：厘米）
        :param file_path: Word文件路径
        :param top: 上边距(cm)，默认2.5cm
        :param bottom: 下边距(cm)，默认2.5cm
        :param left: 左边距(cm)，默认3cm
        :param right: 右边距(cm)，默认2cm
        :return: (状态, 新文件路径, 提示信息)

        示例：
            status, result_path, msg = word_engine.set_page_margins(
                "thesis.docx", top=2.5, bottom=2.5, left=3.0, right=2.0
            )
        """
        from docx.shared import Cm as DocxCm

        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)

            for section in doc.sections:
                section.top_margin = DocxCm(top)
                section.bottom_margin = DocxCm(bottom)
                section.left_margin = DocxCm(left)
                section.right_margin = DocxCm(right)

            doc.save(output_path)
            result_msg = f"页边距设置完成：上{top}cm、下{bottom}cm、左{left}cm、右{right}cm"
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg

        except Exception as e:
            error_msg = f"设置页边距失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 页边距方法结束 ========================

    # ======================== 新增：带横线的页眉方法 ========================
    def set_header_with_border(self, file_path: str,
                               header_text: str = "",
                               font_name: str = "宋体",
                               font_size_pt: int = 9) -> Tuple[str, str, str]:
        """
        设置带底部横线的页眉（论文标准格式）
        :param file_path: Word文件路径
        :param header_text: 页眉文本内容
        :param font_name: 字体名称，默认宋体
        :param font_size_pt: 字号(磅)，默认9磅(小五号约等于9磅)
        :return: (状态, 新文件路径, 提示信息)

        示例：
            status, result_path, msg = word_engine.set_header_with_border(
                "thesis.docx", header_text="某某大学"
            )
        """
        from docx.oxml.ns import qn as docx_qn
        from docx.oxml import OxmlElement

        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)

            for section in doc.sections:
                header = section.header
                # 清空现有内容
                for para in header.paragraphs:
                    para.clear()
                if not header.paragraphs:
                    header.add_paragraph()

                hp = header.paragraphs[0]
                hp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                run = hp.add_run(header_text)
                run.font.name = font_name
                run.font.size = Pt(font_size_pt)
                run.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

                # 在页眉段落下方添加底部边框线
                pPr = hp._p.get_or_add_pPr()
                pBdr = OxmlElement('w:pBdr')
                bottom = OxmlElement('w:bottom')
                bottom.set(docx_qn('w:val'), 'single')
                bottom.set(docx_qn('w:sz'), '4')      # 线宽（半点）
                bottom.set(docx_qn('w:space'), '1')    # 与文字间距(1pt)
                bottom.set(docx_qn('w:color'), 'auto') # 自动颜色(黑色)
                pBdr.append(bottom)
                pPr.append(pBdr)

            doc.save(output_path)
            result_msg = f"带横线页眉设置完成，内容：{header_text}"
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg

        except Exception as e:
            error_msg = f"设置带横线页眉失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 带横线页眉方法结束 ========================

    # ======================== 新增：分节页码格式方法 ========================
    def set_section_page_numbers(self, file_path: str,
                                 first_section_roman: bool = False,
                                 footer_font_name: str = "Times New Roman",
                                 footer_font_size: int = 9,
                                 auto_split_section: bool = True,
                                 roman_section_index: int = 0,
                                 other_sections_arabic: bool = True,
                                 target_section_index: int = -1) -> Tuple[str, str, str]:
        """
        设置文档的页码格式（支持自动分节，支持灵活指定罗马/阿拉伯数字section）：
          - 可指定任意 section 使用罗马数字(I, II, III...)
          - 其余 section 使用阿拉伯数字(1, 2, 3...)，可选从1重新编号
          - 【新增】可指定某个 section 只设阿拉伯数字（纯阿拉伯目标模式），其余不动

        增强功能（v3）：当文档只有1个section但需要混合页码时，
        自动检测"摘要→正文"分界点并插入分节符，实现真正的差异化编页码。
        
        增强功能（v4）：支持"给正文设阿拉伯数字页码"——只操作指定section，其余不动。
        :param file_path: Word文件路径
        :param first_section_roman: 是否启用混合页码模式（默认False）
        :param footer_font_name: 页码字体名称（默认Times New Roman）
        :param footer_font_size: 页码字号(磅)，默认9磅(小五号)
        :param auto_split_section: 是否自动分节（默认True）
        :param roman_section_index: 使用罗马数字的section索引（默认0=第一个section）
                                     设为-1表示不使用罗马数字
        :param other_sections_arabic: 非罗马section是否设为阿拉伯数字（默认True）
                                       设为False则其他section保持原样不动
        :param target_section_index: 纯阿拉伯目标模式的section索引（默认-1=禁用）。
                                      当 first_section_roman=False 且此值 >=0 时，
                                      只对指定section设置阿拉伯数字页码，其余完全不动。
                                      用于处理"给正文部分用阿拉伯数字编页码"这类指令。
        :return: (状态, 新文件路径, 提示信息)

        示例：
            # 摘要(section 0)罗马 + 正文(section 1)阿拉伯（最常见）：
            word_engine.set_section_page_numbers("thesis.docx", first_section_roman=True)
            # 正文(section 1)罗马 + 其他阿拉伯：
            word_engine.set_section_page_numbers("thesis.docx", first_section_roman=True,
                                                  roman_section_index=1)
            # 只有摘要罗马，其余不动：
            word_engine.set_section_page_numbers("thesis.docx", first_section_roman=True,
                                                  other_sections_arabic=False)
            # 全部阿拉伯数字：
            word_engine.set_section_page_numbers("thesis.docx", first_section_roman=False)
            # 【v4】只给正文(section 1)设阿拉伯数字，摘要等其余不动：
            word_engine.set_section_page_numbers("thesis.docx", first_section_roman=False,
                                                  target_section_index=1)
        """
        from docx.oxml.ns import qn as docx_qn
        from docx.oxml import OxmlElement

        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)

            def _add_styled_page_number(paragraph, fmt_type="Arabic"):
                """
                插入带格式的页码域代码（一步到位）
                
                支持两种格式：
                  - "Arabic": PAGE （阿拉伯数字: 1 2 3...）
                  - "Roman":  PAGE \* Roman （罗马数字: I II III...）
                  
                重要：直接在创建时设置正确的域代码文本，
                      避免"先创建再修改"导致的保存不一致问题。
                """
                if fmt_type == "Roman":
                    # 罗马数字格式：PAGE \* Roman （OOXML标准格式）
                    field_code_text = ' PAGE \\* Roman '
                else:
                    # 阿拉伯数字格式（默认）
                    field_code_text = ' PAGE '

                # fldChar begin
                run_begin = paragraph.add_run()
                fld_begin = OxmlElement('w:fldChar')
                fld_begin.set(docx_qn('w:fldCharType'), 'begin')
                run_begin._r.append(fld_begin)

                # instrText - PAGE 域代码（直接使用目标格式）
                run_instr = paragraph.add_run()
                instr = OxmlElement('w:instrText')
                instr.set(docx_qn('xml:space'), 'preserve')
                instr.text = field_code_text  # 一步到位设置正确值
                run_instr._r.append(instr)

                # fldChar separate
                run_sep = paragraph.add_run()
                fld_sep = OxmlElement('w:fldChar')
                fld_sep.set(docx_qn('w:fldCharType'), 'separate')
                run_sep._r.append(fld_sep)

                # fldChar end
                run_end = paragraph.add_run()
                fld_end = OxmlElement('w:fldChar')
                fld_end.set(docx_qn('w:fldCharType'), 'end')
                run_end._r.append(fld_end)

            # ====== 阶段1：智能分节（核心增强）======
            original_section_count = len(doc.sections)
            section_inserted = False

            if first_section_roman and roman_section_index == 0 and auto_split_section and original_section_count == 1:
                # 正文起始关键词列表（按优先级排序）
                body_start_markers = [
                    ('heading', 'Heading 1', ['绪论', '第一章', '第1章']),
                    ('heading', 'Heading 1', ['一、', '1 ']),
                    ('text', None, ['引言', '前言', '正文', 'Introduction']),
                ]

                split_target_element = None
                detected_marker = None

                for marker_type, style_name, keywords in body_start_markers:
                    for i, para in enumerate(doc.paragraphs):
                        text = para.text.strip()
                        if not text:
                            continue

                        is_match = False
                        for kw in keywords:
                            if text.startswith(kw) or text == kw:
                                is_match = True
                                detected_marker = f'{style_name or "文本"}:"{text[:20]}"'
                                break

                        if is_match:
                            # 样式匹配检查
                            if marker_type == 'heading':
                                if para.style and para.style.name == style_name:
                                    split_target_element = para._element
                                    break
                            else:
                                split_target_element = para._element
                                break

                    if split_target_element is not None:
                        break

                # 执行分节：在目标段落的前一个段落末尾插入分节符
                if split_target_element is not None:
                    prev_element = split_target_element.getprevious()

                    if prev_element is not None:
                        # 获取或创建前一个段落的 pPr
                        pPr = prev_element.find(docx_qn('w:pPr'))
                        if pPr is None:
                            pPr = OxmlElement('w:pPr')
                            prev_element.insert(0, pPr)

                        # 创建分节属性 (sectPr)
                        new_sectPr = OxmlElement('w:sectPr')

                        # 设置分节类型为"下一页"
                        sectType = OxmlElement('w:type')
                        sectType.set(docx_qn('w:val'), 'nextPage')
                        new_sectPr.append(sectType)

                        # 复制当前唯一section的属性作为基础
                        current_sectPr = doc.sections[-1]._sectPr
                        for child in list(current_sectPr):
                            if child.tag != docx_qn('w:type'):  # 不复制type
                                new_sectPr.append(child)

                        pPr.append(new_sectPr)
                        section_inserted = True
                        logging.info(f"已自动分节：在 [{detected_marker}] 前插入分节符(下一页)")
                    else:
                        logging.warning("检测到正文起始位置，但它是第一个段落，无法在其前分节")

            # ====== 阶段2：重新加载sections（分节后数量可能变化）======
            sections = list(doc.sections)
            total_sections = len(sections)
            logging.info(f"Sections信息: 原始={original_section_count}, 当前={total_sections}, 新增分节={'是' if section_inserted else '否'}")

            # ====== 阶段3：设置每个section的页码（关键修复：处理linked footer + only_target + 纯阿拉伯目标模式）======
            
            # 【v4】检测是否启用纯阿拉伯目标模式
            _arabic_only_mode = (not first_section_roman and target_section_index >= 0)
            
            for idx, section in enumerate(sections):
                footer = section.footer

                # 根据roman_section_index判断当前section是否使用罗马数字
                is_roman = (first_section_roman and idx == roman_section_index)

                # 【关键】only_target模式（罗马场景）：只操作目标罗马section，其余完全不动
                if not is_roman and first_section_roman and not other_sections_arabic:
                    logging.debug(f"Section {idx}: other_sections_arabic=False，跳过（保持原样）")
                    continue

                # 【v4】纯阿拉伯目标模式：只操作指定section设阿拉伯，其余完全不动
                if _arabic_only_mode and idx != target_section_index:
                    logging.debug(f"Section {idx}: 纯阿拉伯目标模式，非目标(target={target_section_index})，跳过")
                    continue

                # 【关键修复】检查footer是否链接到前一个section
                # linked footer共享同一个XML对象，不能直接覆盖！
                if is_roman:
                    # ====== 罗马数字section ======
                    if not footer.is_linked_to_previous or idx == 0:
                        # 独立footer或首个section：直接写入罗马数字
                        for para in footer.paragraphs:
                            para.clear()
                        if not footer.paragraphs:
                            footer.add_paragraph()

                        fp = footer.paragraphs[0]
                        fp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                        _add_styled_page_number(fp, fmt_type="Roman")

                        for run in fp.runs:
                            run.font.name = footer_font_name
                            run.font.size = Pt(footer_font_size)

                        logging.info(f"Section {idx}: 已设置罗马数字页码格式")
                    else:
                        # linked footer且是罗马数字section（异常情况）：继承前一个即可
                        logging.debug(f"Section {idx}: linked roman footer, inheriting from previous")
                else:
                    # ====== 阿拉伯数字section ======
                    if footer.is_linked_to_previous:
                        # 【核心修复】必须先断开linked链接，否则无法独立设置阿拉伯数字！
                        # linked footer与前节共享同一个XML对象，不断开就会一直显示罗马数字
                        footer.is_linked_to_previous = False
                        logging.debug(f"Section {idx}: 断开footer链接(原为linked)，准备设置阿拉伯数字")

                    # 断开后或本来就是独立的：清空并写入阿拉伯数字
                    for para in footer.paragraphs:
                        para.clear()
                    if not footer.paragraphs:
                        footer.add_paragraph()

                    fp = footer.paragraphs[0]
                    fp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                    _add_styled_page_number(fp, fmt_type="Arabic")

                    for run in fp.runs:
                        run.font.name = footer_font_name
                        run.font.size = Pt(footer_font_size)

                    logging.info(f"Section {idx}: 已设置阿拉伯数字页码格式")

            # ====== 阶段4：阿拉伯数字section从1重新编号（独立于footer操作）======
            # 罗马模式 + other_sections_arabic=True 时重置非目标section的编号
            if other_sections_arabic and not is_roman and first_section_roman:
                sectPr = section._sectPr
                # 添加/修改 pgNumType：十进制，从1开始
                existing_pg_num = sectPr.find(docx_qn('w:pgNumType'))
                if existing_pg_num is not None:
                    sectPr.remove(existing_pg_num)

                pg_num_type = OxmlElement('w:pgNumType')
                pg_num_type.set(docx_qn('w:val'), 'decimal')
                pg_num_type.set(docx_qn('w:start'), '1')  # 关键：从1开始！
                sectPr.append(pg_num_type)
                logging.info(f"Section {idx}: 设置阿拉伯数字页码从1开始重新编号")

            # 【v4】纯阿拉伯目标模式：目标section也重置页码从1开始
            elif _arabic_only_mode and idx == target_section_index:
                sectPr = section._sectPr
                existing_pg_num = sectPr.find(docx_qn('w:pgNumType'))
                if existing_pg_num is not None:
                    sectPr.remove(existing_pg_num)

                pg_num_type = OxmlElement('w:pgNumType')
                pg_num_type.set(docx_qn('w:val'), 'decimal')
                pg_num_type.set(docx_qn('w:start'), '1')
                sectPr.append(pg_num_type)
                logging.info(f"Section {idx}: 纯阿拉伯目标模式，页码从1开始重新编号")

            doc.save(output_path)

            # 构建结果描述
            if _arabic_only_mode:
                roman_desc = (f"使用已有{total_sections}个section："
                              f"Section{target_section_index+1}阿拉伯数字(其余不动)")
            elif first_section_roman:
                if section_inserted:
                    roman_desc = f"自动分节完成({total_sections}个section)：Section{roman_section_index+1}罗马数字+Section2+阿拉伯数字(从1起)"
                elif total_sections >= 2:
                    roman_desc = f"使用已有{total_sections}个section：Section{roman_section_index+1}罗马数字"
                    if other_sections_arabic:
                        roman_desc += "+后续阿拉伯数字(从1起)"
                    else:
                        roman_desc += "(其余不动)"
                else:
                    roman_desc = f"第{roman_section_index+1}section罗马数字（文档仅1个section）"
            else:
                roman_desc = "全部阿拉伯数字"

            result_msg = f"页码格式设置完成：{roman_desc}"
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg

        except Exception as e:
            error_msg = f"设置页码格式失败：{str(e)}"
            logging.error(error_msg)
            import traceback
            logging.debug(traceback.format_exc())
            return "error", "", error_msg
    # ======================== 分节页码格式方法结束 ========================

    # ======================== 新增：按章节设置页眉方法 ========================
    def set_headers_by_section(self, file_path: str,
                                chapter_map: Dict[int, str] = None,
                                default_header: str = "",
                                font_name: str = "宋体",
                                font_size_pt: int = 9) -> Tuple[str, str, str]:
        """
        为每个section设置不同的页眉文本（实现"页眉随章节变化"）
        通过Heading 1标题自动检测章节名称并分配到对应section
        :param file_path: Word文件路径
        :param chapter_map: {section_index: header_text} 映射字典，None则自动检测
        :param default_header: 默认页眉文本（未匹配到章节时使用）
        :param font_name: 页眉字体，默认宋体
        :param font_size_pt: 页眉字号(磅)，默认9磅(小五号)
        :return: (状态, 新文件路径, 提示信息)

        示例（自动检测）：
            status, result_path, msg = word_engine.set_headers_by_section("thesis.docx")

        示例（手动指定）：
            status, result_path, msg = word_engine.set_headers_by_section(
                "thesis.docx",
                chapter_map={0: "", 1: "一、引言", 2: "二、相关工作"}
            )
        """
        from docx.oxml.ns import qn as docx_qn
        from docx.oxml import OxmlElement

        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg

            output_path = file_path  # 直接覆盖原文件
            doc = Document(file_path)

            sections = list(doc.sections)
            total_sections = len(sections)

            if chapter_map is None:
                # 自动检测：找到所有Heading 1作为章节名
                headings = []
                for para in doc.paragraphs:
                    if para.style and para.style.name == "Heading 1":
                        text = para.text.strip()
                        if text and not text.startswith("目录") and not text.startswith("参考文献") and not text.startswith("致谢"):
                            headings.append(text)
                # 将heading分配给section（第1个section通常对应封面/摘要，跳过）
                # 从第2个section开始分配heading，如果只有1个section就全用默认值
                chapter_map = {}
                h_idx = 0
                for s_idx in range(total_sections):
                    if s_idx == 0:
                        chapter_map[s_idx] = ""  # 首页/摘要无页眉
                    elif h_idx < len(headings):
                        chapter_map[s_idx] = headings[h_idx]
                        h_idx += 1
                    else:
                        chapter_map[s_idx] = headings[-1] if headings else default_header

            for s_idx, section in enumerate(sections):
                header_text = chapter_map.get(s_idx, default_header)
                if not header_text:
                    # 空页眉：清空即可
                    for para in section.header.paragraphs:
                        para.clear()
                    continue

                header = section.header
                for para in header.paragraphs:
                    para.clear()
                if not header.paragraphs:
                    header.add_paragraph()

                hp = header.paragraphs[0]
                hp.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                run = hp.add_run(header_text)
                run.font.name = font_name
                run.font.size = Pt(font_size_pt)
                run.element.rPr.rFonts.set(qn('w:eastAsia'), font_name)

                # 添加底部边框线
                pPr = hp._p.get_or_add_pPr()
                pBdr = OxmlElement('w:pBdr')
                bottom = OxmlElement('w:bottom')
                bottom.set(docx_qn('w:val'), 'single')
                bottom.set(docx_qn('w:sz'), '4')
                bottom.set(docx_qn('w:space'), '1')
                bottom.set(docx_qn('w:color'), 'auto')
                pBdr.append(bottom)
                pPr.append(pBdr)

            doc.save(output_path)
            detail = "; ".join(f"Section {k}: '{v}'" for k, v in sorted(chapter_map.items()))
            result_msg = f"按章节页眉设置完成（共{total_sections}个section）: {detail}"
            logging.info(f"{result_msg}，输出文件：{output_path}")
            return "success", output_path, result_msg

        except Exception as e:
            error_msg = f"按章节设置页眉失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 按章节页眉方法结束 ========================