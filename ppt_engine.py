# ppt_engine.py
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
import os
from typing import Any, Callable, Optional, List, Tuple
from .common_utils import validate_file_path, get_output_path, OfficeEngineError, logging
# ======================== 新增：导入性能优化模块 ========================
# 导入在 common_utils.py 中定义的性能优化工具
from .common_utils import (
    performance_counter,  # 性能计数器装饰器
    perf_config,          # 性能配置开关
    DocumentResourcePool, # 文档资源池
    MemoryCache,          # 内存缓存
    BatchProcessor        # 批量处理器
)
import threading  # 线程锁，用于保证线程安全
import gc         # 垃圾回收，用于手动释放内存

class PPTEngine:
    def __init__(self):
        self.supported_ext = ['.pptx', '.ppt']  # 支持的PPT格式
        # ======================== 新增：性能优化相关属性 ========================
        self._presentation_cache = {}  # 演示文稿缓存，避免重复加载同一文件
        self._lock = threading.Lock()  # 线程锁，确保多线程环境下的数据安全
        self._data_cache = MemoryCache(max_size=20)  # 数据缓存，默认缓存20个PPT的内容

     # ======================== 新增：资源清理方法 ========================
    def close(self):
        """
        关闭引擎，释放所有资源，防止内存泄漏
        此方法应被显式调用，或在资源池释放时自动调用
        """
        with self._lock:
            for prs in self._presentation_cache.values():
                try:
                    # python-pptx 的 Presentation 对象没有 close 方法，此处清理引用
                    del prs
                except:
                    pass
            self._presentation_cache.clear()
            self._data_cache.clear()  # 清空内存缓存
        gc.collect()  # 触发垃圾回收
        logging.debug("PPTEngine 资源已释放")

    def read_ppt(self, file_path: str) -> List[Tuple[int, str]]:
        """
        读取PPT文档所有幻灯片内容
        :param file_path: PPT文件绝对路径
        :return: 列表，每个元素为(幻灯片编号, 幻灯片文本内容)
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        try:
            prs = Presentation(file_path)
            slides_content = []
            
            for i, slide in enumerate(prs.slides, 1):
                slide_text = []
                # 提取幻灯片中的文本
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text = shape.text.strip()
                        if text:
                            slide_text.append(text)
                    # 处理表格中的文本
                    elif shape.has_table:
                        table = shape.table
                        for row in table.rows:
                            for cell in row.cells:
                                cell_text = cell.text.strip()
                                if cell_text:
                                    slide_text.append(cell_text)
                
                slides_content.append((i, "\n".join(slide_text)))
            
            logging.info(f"成功读取PPT文件：{file_path}，幻灯片数量：{len(slides_content)}")
            return slides_content
        except Exception as e:
            raise OfficeEngineError(f"读取PPT失败：{str(e)}")

    def create_ppt(self, output_path: Optional[str] = None) -> str:
        """
        创建新的PPT文档
        :param output_path: 输出文件路径（None则自动生成）
        :return: 创建的PPT文件路径
        """
        if not output_path:
            output_path = "new_presentation.pptx"
        
        try:
            prs = Presentation()
            # 添加标题幻灯片
            title_slide_layout = prs.slide_layouts[0]
            slide = prs.slides.add_slide(title_slide_layout)
            title = slide.shapes.title
            subtitle = slide.placeholders[1]
            title.text = "新演示文稿"
            subtitle.text = "使用PPT引擎创建"
            
            prs.save(output_path)
            logging.info(f"PPT创建完成，文件：{output_path}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"创建PPT失败：{str(e)}")

    def add_slide(self, file_path: str, slide_type: str = "title_and_content", 
                  title: str = "", content: str = "") -> str:
        """
        向PPT添加新幻灯片
        :param file_path: PPT文件路径
        :param slide_type: 幻灯片类型（title_and_content/title_only/blank）
        :param title: 幻灯片标题
        :param content: 幻灯片内容
        :return: 修改后新文件的路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        output_path = get_output_path(file_path, "_added_slide")
        
        try:
            prs = Presentation(file_path)
            
            # 选择幻灯片布局
            layout_map = {
                "title_and_content": 1,  # 标题和内容
                "title_only": 5,         # 仅标题
                "blank": 6               # 空白
            }
            
            if slide_type not in layout_map:
                raise OfficeEngineError(f"不支持的幻灯片类型：{slide_type}，支持：{list(layout_map.keys())}")
            
            slide_layout = prs.slide_layouts[layout_map[slide_type]]
            slide = prs.slides.add_slide(slide_layout)
            
            # 设置标题
            if title and hasattr(slide.shapes, 'title'):
                title_shape = slide.shapes.title
                title_shape.text = title
            
            # 设置内容（仅适用于标题和内容布局）
            if content and slide_type == "title_and_content":
                content_shape = slide.placeholders[1]
                content_shape.text = content
            
            prs.save(output_path)
            logging.info(f"幻灯片添加完成，输出文件：{output_path}，类型：{slide_type}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"添加幻灯片失败：{str(e)}")

    def modify_text_style(self, file_path: str, slide_num: int, font_name: str = "微软雅黑", 
                         font_size: int = 18, font_color: str = "000000") -> str:
        """
        修改PPT中指定幻灯片的文本样式
        :param file_path: PPT文件路径
        :param slide_num: 幻灯片编号（从1开始）
        :param font_name: 字体名称
        :param font_size: 字号（磅）
        :param font_color: 字体颜色（十六进制，如"FF0000"为红色）
        :return: 修改后新文件的路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        output_path = get_output_path(file_path, "_styled")
        
        try:
            prs = Presentation(file_path)
            
            # 检查幻灯片编号有效性
            if slide_num < 1 or slide_num > len(prs.slides):
                raise OfficeEngineError(f"幻灯片编号 {slide_num} 无效，有效范围：1-{len(prs.slides)}")
            
            slide = prs.slides[slide_num - 1]
            
            # 解析颜色
            if font_color.startswith("#"):
                font_color = font_color[1:]
            color_r = int(font_color[0:2], 16)
            color_g = int(font_color[2:4], 16)
            color_b = int(font_color[4:6], 16)
            
            # 修改所有文本形状的样式
            for shape in slide.shapes:
                if hasattr(shape, "text_frame"):
                    text_frame = shape.text_frame
                    for paragraph in text_frame.paragraphs:
                        for run in paragraph.runs:
                            run.font.name = font_name
                            run.font.size = Pt(font_size)
                            run.font.color.rgb = RGBColor(color_r, color_g, color_b)
            
            prs.save(output_path)
            logging.info(f"PPT文本样式修改完成，输出文件：{output_path}，幻灯片：{slide_num}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"修改PPT文本样式失败：{str(e)}")

    def insert_image(self, file_path: str, slide_num: int, image_path: str, 
                    left: float = 1.0, top: float = 1.0, width: float = 4.0, height: float = 3.0) -> str:
        """
        向PPT指定幻灯片插入图片
        :param file_path: PPT文件路径
        :param slide_num: 幻灯片编号（从1开始）
        :param image_path: 图片文件路径
        :param left: 图片左边缘位置（英寸）
        :param top: 图片上边缘位置（英寸）
        :param width: 图片宽度（英寸）
        :param height: 图片高度（英寸）
        :return: 修改后新文件的路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        # 检查图片文件是否存在
        if not os.path.exists(image_path):
            raise OfficeEngineError(f"图片文件不存在：{image_path}")
        
        output_path = get_output_path(file_path, "_with_image")
        
        try:
            prs = Presentation(file_path)
            
            # 检查幻灯片编号有效性
            if slide_num < 1 or slide_num > len(prs.slides):
                raise OfficeEngineError(f"幻灯片编号 {slide_num} 无效，有效范围：1-{len(prs.slides)}")
            
            slide = prs.slides[slide_num - 1]
            
            # 插入图片
            slide.shapes.add_picture(
                image_path, 
                Inches(left), 
                Inches(top), 
                Inches(width), 
                Inches(height)
            )
            
            prs.save(output_path)
            logging.info(f"图片插入完成，输出文件：{output_path}，幻灯片：{slide_num}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"插入图片失败：{str(e)}")

    def export_to_pdf(self, file_path: str, pdf_output_path: Optional[str] = None) -> str:
        """
        将PPT导出为PDF（需要系统安装PowerPoint或使用其他转换工具）
        注意：此功能需要系统支持，python-pptx本身不支持直接导出PDF
        :param file_path: PPT文件路径
        :param pdf_output_path: PDF输出路径（None则自动生成）
        :return: PDF文件路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        if not pdf_output_path:
            pdf_output_path = get_output_path(file_path, "_exported").replace(".pptx", ".pdf").replace(".ppt", ".pdf")
        
        try:
            # 方法1：使用comtypes（需要安装PowerPoint）
            try:
                import comtypes.client
                powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
                powerpoint.Visible = 1
                
                deck = powerpoint.Presentations.Open(os.path.abspath(file_path))
                deck.SaveAs(os.path.abspath(pdf_output_path), 32)  # 32 = ppSaveAsPDF
                deck.Close()
                powerpoint.Quit()
                
                logging.info(f"PPT导出PDF完成，输出文件：{pdf_output_path}")
                return pdf_output_path
            except ImportError:
                logging.warning("comtypes未安装，尝试方法2")
            except Exception as e:
                logging.warning(f"comtypes转换失败：{str(e)}")
            
            # 方法2：使用外部工具（如LibreOffice）
            import subprocess
            # 需要系统安装LibreOffice
            libreoffice_path = "C:\\Program Files\\LibreOffice\\program\\soffice.exe"
            if os.path.exists(libreoffice_path):
                cmd = [
                    libreoffice_path,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", os.path.dirname(pdf_output_path),
                    os.path.abspath(file_path)
                ]
                subprocess.run(cmd, check=True)
                logging.info(f"PPT导出PDF完成（使用LibreOffice），输出文件：{pdf_output_path}")
                return pdf_output_path
            else:
                raise OfficeEngineError("PDF导出失败：请安装PowerPoint或LibreOffice，或使用其他PDF转换工具")
                
        except Exception as e:
            raise OfficeEngineError(f"PPT导出PDF失败：{str(e)}")
     # ======================== 优化：为核心方法添加性能计数器 ========================
    @performance_counter  # 装饰器将自动记录此方法的执行时间
    def read_ppt(self, file_path: str, use_cache: bool = True) -> List[Tuple[int, str]]:
        """
        读取PPT文档所有幻灯片内容（性能优化版）
        :param file_path: PPT文件绝对路径
        :param use_cache: 是否使用缓存加速读取（默认启用）
        :return: 列表，每个元素为(幻灯片编号, 幻灯片文本内容)
        """
        # ======================== 新增：缓存检查逻辑 ========================
        if use_cache and perf_config.caching_enabled:
            cache_key = f"read_ppt_{file_path}"
            cached_result = self._data_cache.get(cache_key)
            if cached_result is not None:
                logging.debug(f"从缓存读取PPT内容: {file_path}")
                return cached_result
        # ======================== 缓存检查逻辑结束 ========================
        
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        try:
            # ======================== 优化：使用缓存避免重复加载 ========================
            with self._lock:
                if file_path in self._presentation_cache:
                    prs = self._presentation_cache[file_path]
                    logging.debug(f"使用缓存的Presentation对象: {file_path}")
                else:
                    prs = Presentation(file_path)
                    if len(self._presentation_cache) < 10:  # 限制缓存大小
                        self._presentation_cache[file_path] = prs
            # ======================== 缓存优化结束 ========================
            
            slides_content = []
            
            for i, slide in enumerate(prs.slides, 1):
                slide_text = []
                # 提取幻灯片中的文本
                for shape in slide.shapes:
                    if hasattr(shape, "text"):
                        text = shape.text.strip()
                        if text:
                            slide_text.append(text)
                    # 处理表格中的文本
                    elif shape.has_table:
                        table = shape.table
                        for row in table.rows:
                            for cell in row.cells:
                                cell_text = cell.text.strip()
                                if cell_text:
                                    slide_text.append(cell_text)
                
                slides_content.append((i, "\n".join(slide_text)))
            
            logging.info(f"成功读取PPT文件：{file_path}，幻灯片数量：{len(slides_content)}")
            
            # ======================== 新增：将结果存入缓存 ========================
            if use_cache and perf_config.caching_enabled:
                self._data_cache.set(cache_key, slides_content, ttl=300)  # 缓存5分钟
            # ======================== 缓存存储结束 ========================
            
            return slides_content
        except Exception as e:
            raise OfficeEngineError(f"读取PPT失败：{str(e)}")

    @performance_counter
    def create_ppt(self, output_path: Optional[str] = None) -> str:
        """
        创建新的PPT文档
        :param output_path: 输出文件路径（None则自动生成）
        :return: 创建的PPT文件路径
        """
        if not output_path:
            output_path = "new_presentation.pptx"
        
        try:
            prs = Presentation()
            # 添加标题幻灯片
            title_slide_layout = prs.slide_layouts[0]
            slide = prs.slides.add_slide(title_slide_layout)
            title = slide.shapes.title
            subtitle = slide.placeholders[1]
            title.text = "新演示文稿"
            subtitle.text = "使用PPT引擎创建"
            
            prs.save(output_path)
            logging.info(f"PPT创建完成，文件：{output_path}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"创建PPT失败：{str(e)}")

    # ======================== 新增：创建测试PPT文件方法 ========================
    @performance_counter
    def create_test_ppt(self, file_path: str = "test_presentation.pptx") -> Tuple[str, str, str]:
        """
        创建测试用的PPT文件，包含示例幻灯片（仅供测试使用）
        与其他引擎的测试文件创建方法保持接口一致
        :param file_path: 输出文件路径
        :return: (状态, 文件路径, 提示信息)
        """
        try:
            prs = Presentation()
            
            # 第一张幻灯片：标题幻灯片
            title_slide = prs.slide_layouts[0]
            slide1 = prs.slides.add_slide(title_slide)
            slide1.shapes.title.text = "性能测试演示文稿"
            slide1.placeholders[1].text = "PPT引擎性能优化测试"
            
            # 第二张幻灯片：标题和内容
            content_slide = prs.slide_layouts[1]
            slide2 = prs.slides.add_slide(content_slide)
            slide2.shapes.title.text = "优化功能列表"
            content = slide2.placeholders[1]
            content.text = "• 性能计数器装饰器\n• 资源池与实例复用\n• 内存缓存机制\n• 批量并行处理\n• 可配置的性能开关"
            
            # 第三张幻灯片：空白幻灯片，用于后续测试
            blank_slide = prs.slide_layouts[6]
            slide3 = prs.slides.add_slide(blank_slide)
            
            prs.save(file_path)
            
            logging.info(f"测试PPT文件创建成功：{file_path}")
            return "success", file_path, f"测试PPT文件创建成功：{file_path}"
        except Exception as e:
            error_msg = f"创建测试PPT文件失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 测试文件创建方法结束 ========================

    @performance_counter
    def add_slide(self, file_path: str, slide_type: str = "title_and_content", 
                  title: str = "", content: str = "") -> str:
        """
        向PPT添加新幻灯片
        :param file_path: PPT文件路径
        :param slide_type: 幻灯片类型（title_and_content/title_only/blank）
        :param title: 幻灯片标题
        :param content: 幻灯片内容
        :return: 修改后新文件的路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        output_path = get_output_path(file_path, "_added_slide")
        
        try:
            prs = Presentation(file_path)
            
            # 选择幻灯片布局
            layout_map = {
                "title_and_content": 1,  # 标题和内容
                "title_only": 5,         # 仅标题
                "blank": 6               # 空白
            }
            
            if slide_type not in layout_map:
                raise OfficeEngineError(f"不支持的幻灯片类型：{slide_type}，支持：{list(layout_map.keys())}")
            
            slide_layout = prs.slide_layouts[layout_map[slide_type]]
            slide = prs.slides.add_slide(slide_layout)
            
            # 设置标题
            if title and hasattr(slide.shapes, 'title'):
                title_shape = slide.shapes.title
                title_shape.text = title
            
            # 设置内容（仅适用于标题和内容布局）
            if content and slide_type == "title_and_content":
                content_shape = slide.placeholders[1]
                content_shape.text = content
            
            prs.save(output_path)
            logging.info(f"幻灯片添加完成，输出文件：{output_path}，类型：{slide_type}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"添加幻灯片失败：{str(e)}")

    @performance_counter
    def modify_text_style(self, file_path: str, slide_num: int, font_name: str = "微软雅黑", 
                         font_size: int = 18, font_color: str = "000000") -> str:
        """
        修改PPT中指定幻灯片的文本样式
        :param file_path: PPT文件路径
        :param slide_num: 幻灯片编号（从1开始）
        :param font_name: 字体名称
        :param font_size: 字号（磅）
        :param font_color: 字体颜色（十六进制，如"FF0000"为红色）
        :return: 修改后新文件的路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        output_path = get_output_path(file_path, "_styled")
        
        try:
            prs = Presentation(file_path)
            
            # 检查幻灯片编号有效性
            if slide_num < 1 or slide_num > len(prs.slides):
                raise OfficeEngineError(f"幻灯片编号 {slide_num} 无效，有效范围：1-{len(prs.slides)}")
            
            slide = prs.slides[slide_num - 1]
            
            # 解析颜色
            if font_color.startswith("#"):
                font_color = font_color[1:]
            color_r = int(font_color[0:2], 16)
            color_g = int(font_color[2:4], 16)
            color_b = int(font_color[4:6], 16)
            
            # 修改所有文本形状的样式
            for shape in slide.shapes:
                if hasattr(shape, "text_frame"):
                    text_frame = shape.text_frame
                    for paragraph in text_frame.paragraphs:
                        for run in paragraph.runs:
                            run.font.name = font_name
                            run.font.size = Pt(font_size)
                            run.font.color.rgb = RGBColor(color_r, color_g, color_b)
            
            prs.save(output_path)
            logging.info(f"PPT文本样式修改完成，输出文件：{output_path}，幻灯片：{slide_num}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"修改PPT文本样式失败：{str(e)}")

    @performance_counter
    def insert_image(self, file_path: str, slide_num: int, image_path: str, 
                    left: float = 1.0, top: float = 1.0, width: float = 4.0, height: float = 3.0) -> str:
        """
        向PPT指定幻灯片插入图片
        :param file_path: PPT文件路径
        :param slide_num: 幻灯片编号（从1开始）
        :param image_path: 图片文件路径
        :param left: 图片左边缘位置（英寸）
        :param top: 图片上边缘位置（英寸）
        :param width: 图片宽度（英寸）
        :param height: 图片高度（英寸）
        :return: 修改后新文件的路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        # 检查图片文件是否存在
        if not os.path.exists(image_path):
            raise OfficeEngineError(f"图片文件不存在：{image_path}")
        
        output_path = get_output_path(file_path, "_with_image")
        
        try:
            prs = Presentation(file_path)
            
            # 检查幻灯片编号有效性
            if slide_num < 1 or slide_num > len(prs.slides):
                raise OfficeEngineError(f"幻灯片编号 {slide_num} 无效，有效范围：1-{len(prs.slides)}")
            
            slide = prs.slides[slide_num - 1]
            
            # 插入图片
            slide.shapes.add_picture(
                image_path, 
                Inches(left), 
                Inches(top), 
                Inches(width), 
                Inches(height)
            )
            
            prs.save(output_path)
            logging.info(f"图片插入完成，输出文件：{output_path}，幻灯片：{slide_num}")
            return output_path
        except Exception as e:
            raise OfficeEngineError(f"插入图片失败：{str(e)}")

    @performance_counter
    def export_to_pdf(self, file_path: str, pdf_output_path: Optional[str] = None) -> str:
        """
        将PPT导出为PDF（需要系统安装PowerPoint或使用其他转换工具）
        注意：此功能需要系统支持，python-pptx本身不支持直接导出PDF
        :param file_path: PPT文件路径
        :param pdf_output_path: PDF输出路径（None则自动生成）
        :return: PDF文件路径
        """
        valid, error_msg = validate_file_path(file_path, self.supported_ext)
        if not valid:
            raise OfficeEngineError(error_msg)
        
        if not pdf_output_path:
            pdf_output_path = get_output_path(file_path, "_exported").replace(".pptx", ".pdf").replace(".ppt", ".pdf")
        
        try:
            # 方法1：使用comtypes（需要安装PowerPoint）
            try:
                import comtypes.client
                powerpoint = comtypes.client.CreateObject("PowerPoint.Application")
                powerpoint.Visible = 1
                
                deck = powerpoint.Presentations.Open(os.path.abspath(file_path))
                deck.SaveAs(os.path.abspath(pdf_output_path), 32)  # 32 = ppSaveAsPDF
                deck.Close()
                powerpoint.Quit()
                
                logging.info(f"PPT导出PDF完成，输出文件：{pdf_output_path}")
                return pdf_output_path
            except ImportError:
                logging.warning("comtypes未安装，尝试方法2")
            except Exception as e:
                logging.warning(f"comtypes转换失败：{str(e)}")
            
            # 方法2：使用外部工具（如LibreOffice）
            import subprocess
            # 需要系统安装LibreOffice
            libreoffice_path = "C:\\Program Files\\LibreOffice\\program\\soffice.exe"
            if os.path.exists(libreoffice_path):
                cmd = [
                    libreoffice_path,
                    "--headless",
                    "--convert-to", "pdf",
                    "--outdir", os.path.dirname(pdf_output_path),
                    os.path.abspath(file_path)
                ]
                subprocess.run(cmd, check=True)
                logging.info(f"PPT导出PDF完成（使用LibreOffice），输出文件：{pdf_output_path}")
                return pdf_output_path
            else:
                raise OfficeEngineError("PDF导出失败：请安装PowerPoint或LibreOffice，或使用其他PDF转换工具")
                
        except Exception as e:
            raise OfficeEngineError(f"PPT导出PDF失败：{str(e)}")

    # ======================== 新增：使用资源池处理PPT文档 ========================
    @performance_counter
    def process_with_resource_pool(self, file_path: str,
                                 process_func: Callable) -> Tuple[str, Any, str]:
        """
        使用资源池处理PPT文档，复用引擎实例
        减少引擎初始化开销，提升批量处理性能
        :param file_path: 文件路径
        :param process_func: 处理函数，接收PPTEngine实例和文件路径
        :return: (状态, 结果, 提示信息)
        """
        from .common_utils import DocumentResourcePool
        pool = DocumentResourcePool()
        engine = pool.get_engine('ppt', self.__class__)
        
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

    # ======================== 新增：批量处理PPT文件方法 ========================
    @performance_counter
    def batch_process_ppts(self, file_paths: List[str],
                          process_func: Callable,
                          use_multiprocessing: bool = False,
                          batch_size: int = 5) -> Tuple[str, List[Any], str]:
        """
        批量处理多个PPT文件，支持并行处理
        适用于批量内容提取、格式修改等场景
        :param file_paths: 文件路径列表
        :param process_func: 处理函数，接收文件路径返回处理结果
        :param use_multiprocessing: 是否使用多进程（适用于CPU密集型任务）
        :param batch_size: 批处理大小，控制并发数
        :return: (状态, 结果列表, 提示信息)
        """
        try:
            processor = BatchProcessor(use_multiprocessing=use_multiprocessing)
            results = processor.process_files(file_paths, process_func, batch_size)
            
            # 统计处理结果
            success_count = sum(1 for r in results if r is not None)
            result_msg = f"批量处理完成，成功{success_count}/{len(file_paths)}个PPT文件"
            
            return "success", results, result_msg
            
        except Exception as e:
            error_msg = f"批量处理PPT文件失败：{str(e)}"
            logging.error(error_msg)
            return "error", [], error_msg
    # ======================== 批量处理方法结束 ========================

    # ======================== 新增：快速内容提取方法（优化版） ========================
    @performance_counter
    def extract_content_fast(self, file_path: str,
                           extract_type: str = "slide_text") -> Tuple[str, Any, str]:
        """
        快速提取PPT文档内容，优化读取性能
        支持多种提取类型，并利用缓存加速
        :param file_path: PPT文件路径
        :param extract_type: 提取类型（slide_text/slide_count/shape_info）
        :return: (状态, 提取内容, 提示信息)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", None, error_msg
            
            # 使用缓存检查
            cache_key = f"extract_{extract_type}_{file_path}"
            if perf_config.caching_enabled:
                cached_result = self._data_cache.get(cache_key)
                if cached_result is not None:
                    return "success", cached_result, "从缓存获取内容"
            
            prs = Presentation(file_path)
            
            # 在 extract_content_fast 方法中修改
            if extract_type == "shape_info":
                # 提取形状信息（统计信息）
                shape_stats = {
                    'total_slides': len(prs.slides),
                    'slides': []
                }
                for i, slide in enumerate(prs.slides, 1):
                    # 安全地检查是否有标题
                    has_title = False
                    if hasattr(slide, 'shapes') and hasattr(slide.shapes, 'title'):
                        title_shape = slide.shapes.title
                        if title_shape and hasattr(title_shape, 'text') and title_shape.text:
                            has_title = True
                    
                    slide_info = {
                        'slide_number': i,
                        'shape_count': len(slide.shapes),
                        'has_title': has_title,
                        'has_table': any(shape.has_table for shape in slide.shapes)
                    }
                    shape_stats['slides'].append(slide_info)
                result = shape_stats
                
            elif extract_type == "slide_count":
                # 快速统计幻灯片数量
                result = len(prs.slides)
                
            elif extract_type == "shape_info":
                # 提取形状信息（统计信息）
                shape_stats = {
                    'total_slides': len(prs.slides),
                    'slides': []
                }
                for i, slide in enumerate(prs.slides, 1):
                    slide_info = {
                        'slide_number': i,
                        'shape_count': len(slide.shapes),
                        'has_title': hasattr(slide.shapes, 'title') and slide.shapes.title.text,
                        'has_table': any(shape.has_table for shape in slide.shapes)
                    }
                    shape_stats['slides'].append(slide_info)
                result = shape_stats
                
            else:
                return "error", None, f"不支持的提取类型：{extract_type}"
            
            # 保存到缓存
            if perf_config.caching_enabled:
                self._data_cache.set(cache_key, result, ttl=300)  # 缓存5分钟
            
            return "success", result, f"内容提取完成，类型：{extract_type}"
            
        except Exception as e:
            error_msg = f"内容提取失败：{str(e)}"
            logging.error(error_msg)
            return "error", None, error_msg
    # ======================== 快速内容提取方法结束 ========================

    # ======================== 新增：性能模式配置方法 ========================
    def enable_performance_mode(self, enable: bool = True):
        """
        启用/禁用性能模式，控制性能优化开关
        此方法与ExcelEngine和WordEngine保持一致
        """
        if enable:
            perf_config.enable_performance_mode()
            logging.info("PPT引擎性能模式已启用")
        else:
            perf_config.disable_performance_mode()
            logging.info("PPT引擎性能模式已禁用")
    # ======================== 性能模式配置方法结束 ========================

    # ======================== 新增：DataFrame 转 PPT 方法 ========================
    @performance_counter
    def save_df_to_ppt(self, df_or_path, output_path: str, title: str = "数据报告") -> Tuple[str, str, str]:
        """
        将 DataFrame 或 Excel 文件数据生成为 PPT 表格幻灯片
        :param df_or_path: DataFrame 对象 或 Excel 文件路径
        :param output_path: 输出 PPT 文件路径
        :param title: PPT 标题（默认"数据报告"）
        :return: (状态, 输出路径, 提示信息)
        
        示例：
        1. DataFrame 输入：
           df = pd.DataFrame({'部门': ['华东', '华南'], '销售额': [10000, 8000]})
           status, path, msg = ppt_engine.save_df_to_ppt(df, "output.pptx", title="销售汇报")
        
        2. Excel 文件输入：
           status, path, msg = ppt_engine.save_df_to_ppt("sales.xlsx", "output.pptx", title="销售汇报")
        """
        import pandas as pd
        
        try:
            # 输入类型判断
            if isinstance(df_or_path, str):
                # 文件路径输入：读取 Excel
                valid, error_msg = validate_file_path(df_or_path, ['.xlsx', '.xls'])
                if not valid:
                    return "error", "", error_msg
                
                df = pd.read_excel(df_or_path)
                logging.info(f"从Excel文件读取数据：{df_or_path}")
            elif isinstance(df_or_path, pd.DataFrame):
                # DataFrame 输入
                df = df_or_path
            else:
                return "error", "", f"不支持的输入类型：{type(df_or_path)}，需要 DataFrame 或 Excel 文件路径"
            
            # 检查数据是否为空
            if df.empty:
                return "error", "", "DataFrame 为空，无法生成 PPT"
            
            # 创建 PPT
            prs = Presentation()
            
            # 第一张幻灯片：标题页
            title_slide_layout = prs.slide_layouts[0]
            title_slide = prs.slides.add_slide(title_slide_layout)
            title_slide.shapes.title.text = title
            title_slide.placeholders[1].text = f"共 {len(df)} 条数据记录"
            
            # 第二张幻灯片：数据表格
            # 使用"空白"布局，手动添加标题和表格
            blank_layout = prs.slide_layouts[6]
            data_slide = prs.slides.add_slide(blank_layout)
            
            # 添加标题文本框
            left = Inches(0.5)
            top = Inches(0.3)
            width = Inches(9)
            height = Inches(0.6)
            
            title_box = data_slide.shapes.add_textbox(left, top, width, height)
            title_frame = title_box.text_frame
            title_frame.text = "数据详情"
            title_frame.paragraphs[0].font.size = Pt(24)
            title_frame.paragraphs[0].font.bold = True
            
            # 计算表格尺寸
            rows = min(len(df) + 1, 15)  # 最多显示15行（含表头）
            cols = len(df.columns)
            
            # 表格尺寸限制
            if cols > 10:
                # 列太多时只显示前10列
                df = df.iloc[:, :10]
                cols = 10
                logging.warning("数据列数超过10列，仅显示前10列")
            
            # 表格位置和大小
            table_left = Inches(0.5)
            table_top = Inches(1.0)
            table_width = Inches(9)
            row_height = Inches(0.4)
            table_height = Inches(rows * 0.4)
            
            # 创建表格
            table = data_slide.shapes.add_table(rows, cols, table_left, table_top, table_width, table_height).table
            
            # 设置表头
            for col_idx, col_name in enumerate(df.columns):
                cell = table.cell(0, col_idx)
                cell.text = str(col_name)
                cell.text_frame.paragraphs[0].font.bold = True
                cell.text_frame.paragraphs[0].font.size = Pt(12)
            
            # 填充数据行
            for row_idx in range(min(len(df), rows - 1)):
                for col_idx, col_name in enumerate(df.columns):
                    cell = table.cell(row_idx + 1, col_idx)
                    value = df.iloc[row_idx, col_idx]
                    cell.text = str(value) if pd.notna(value) else ""
                    cell.text_frame.paragraphs[0].font.size = Pt(10)
            
            # 如果数据超过15行，添加提示
            if len(df) > 14:
                note_box = data_slide.shapes.add_textbox(Inches(0.5), Inches(6.5), Inches(9), Inches(0.3))
                note_box.text_frame.text = f"注：仅显示前14条数据，共 {len(df)} 条记录"
                note_box.text_frame.paragraphs[0].font.size = Pt(10)
                note_box.text_frame.paragraphs[0].font.italic = True
            
            # 保存文件
            prs.save(output_path)
            
            logging.info(f"PPT生成成功：{output_path}，数据行数：{len(df)}")
            return "success", output_path, f"PPT生成成功，共 {len(df)} 条数据，文件：{output_path}"
            
        except Exception as e:
            error_msg = f"生成PPT失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== DataFrame 转 PPT 方法结束 ========================