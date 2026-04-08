# excel_engine.py
import os
import re
import pandas as pd
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment, numbers
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.utils import get_column_letter, column_index_from_string
import numpy as np
from typing import Callable, Optional, List, Dict, Union, Tuple, Any
from .common_utils import validate_file_path, get_output_path, write_df_to_new_sheet, find_best_match, find_best_column_match, OfficeEngineError, logging
import warnings
# ======================== 新增：性能优化相关导入 ========================
import threading
import gc
from .common_utils import performance_counter, perf_config, MemoryCache, DocumentResourcePool
from openpyxl import Workbook as OpenpyxlWorkbook
from openpyxl.reader.excel import load_workbook as openpyxl_load_workbook

warnings.filterwarnings('ignore')

class ExcelEngine:
    def __init__(self):
        self.supported_ext = ['.xlsx', '.xls']  # 支持的Excel格式
          # ======================== 新增：性能优化相关属性 ========================
        self._workbook_cache = {}  # 工作簿缓存，避免重复加载
        self._data_cache = MemoryCache(max_size=50)  # 数据缓存，缓存最近处理的数据
        self._lock = threading.Lock()  # 线程锁，保证线程安全

    def close(self):
        """关闭引擎，释放所有资源，防止内存泄漏"""
        # ======================== 新增：资源清理逻辑 ========================
        with self._lock:
            for wb in self._workbook_cache.values():
                try:
                    wb.close()
                except:
                    pass
            self._workbook_cache.clear()
            self._data_cache.clear()
        # ======================== 资源清理逻辑结束 ========================

    # 【新增方法】save_df_to_excel
    # 【修改原因】原有的 ExcelEngine 只有读取和操作现有 Excel 的方法（read_excel, filter_data 等），
    # 但缺少"将新的 DataFrame 数据保存为 Excel 文件"的能力。
    # 当用户说"把结果存入 xxx.xlsx"时，模型生成的代码需要调用一个写入方法。
    # 之前模型会猜测 .write_to_excel()、.save_excel() 等不存在的方法名，
    # 导致运行时报 AttributeError。新增此方法后，模型有了明确的写入 API 可以调用。
    # 同时在 instruction_parser.py 的自动修正中，也把这些猜测的方法名映射到 save_df_to_excel。
    def save_df_to_excel(self, df, output_path: str, sheet_name: str = "Sheet1",
                         index: bool = False, auto_adjust: bool = True,
                         overwrite_sheet: bool = False, force_new: bool = True) -> Tuple[str, str, str]:
        """
        将 pandas DataFrame 保存为 Excel 文件
        - force_new=True（默认）：目标文件直接覆盖新建，适用于保存结果/导出场景
        - force_new=False：源数据保护模式，追加新工作表，不覆盖原有工作表
          - 若工作表已存在且 overwrite_sheet=False：自动重命名（追加序号）
          - 若目标文件不存在：新建文件

        :param df: 要保存的 pandas DataFrame
        :param output_path: 输出文件路径（如 "C:/Users/xxx/Desktop/result.xlsx"）
        :param sheet_name: 工作表名称，默认 "Sheet1"
        :param index: 是否保存行索引，默认 False
        :param auto_adjust: 是否自动调整列宽，默认 True
        :param overwrite_sheet: force_new=False 时，是否允许覆盖同名工作表，默认 False
        :param force_new: 是否覆盖新建文件（True=直接覆盖写入，False=保护模式追加），默认 True
        :return: (状态, 文件路径, 提示信息)
        """
        try:
            import pandas as pd
            if not isinstance(df, pd.DataFrame):
                return "error", "", f"参数 df 必须是 pandas DataFrame，当前类型为 {type(df).__name__}"

            if not output_path.endswith('.xlsx'):
                output_path = output_path.rsplit('.', 1)[0] + '.xlsx'

            # 确保输出目录存在
            output_dir = os.path.dirname(output_path)
            if output_dir and not os.path.exists(output_dir):
                os.makedirs(output_dir, exist_ok=True)

            file_exists = os.path.exists(output_path)

            # ── force_new=True：直接覆盖新建 ───────────────────────────────
            if force_new:
                actual_sheet_name = sheet_name
                with pd.ExcelWriter(output_path, engine='openpyxl', mode='w') as writer:
                    df.to_excel(writer, index=index, sheet_name=actual_sheet_name)
                    if auto_adjust:
                        self._adjust_column_width(writer.sheets[actual_sheet_name])
            else:
                # ── 源数据保护模式：处理工作表名冲突 ────────────────────────
                actual_sheet_name = sheet_name
                if file_exists and not overwrite_sheet:
                    try:
                        existing_wb = load_workbook(output_path, read_only=True)
                        existing_sheets = existing_wb.sheetnames
                        existing_wb.close()
                    except Exception:
                        existing_sheets = []

                    if actual_sheet_name in existing_sheets:
                        # 自动重命名：追加序号，避免覆盖
                        counter = 2
                        while f"{sheet_name}_{counter}" in existing_sheets:
                            counter += 1
                        actual_sheet_name = f"{sheet_name}_{counter}"
                        logging.warning(
                            f"[源数据保护] 工作表 '{sheet_name}' 已存在，"
                            f"自动重命名为 '{actual_sheet_name}' 以保护原数据"
                        )

                # 写入：追加模式 vs 新建模式
                if file_exists:
                    with pd.ExcelWriter(output_path, engine='openpyxl',
                                        mode='a', if_sheet_exists='replace' if overwrite_sheet else 'new') as writer:
                        df.to_excel(writer, index=index, sheet_name=actual_sheet_name)
                        if auto_adjust:
                            self._adjust_column_width(writer.sheets[actual_sheet_name])
                else:
                    with pd.ExcelWriter(output_path, engine='openpyxl', mode='w') as writer:
                        df.to_excel(writer, index=index, sheet_name=actual_sheet_name)
                        if auto_adjust:
                            self._adjust_column_width(writer.sheets[actual_sheet_name])

            if not os.path.exists(output_path):
                return "error", "", f"文件保存失败：{output_path}"

            if force_new:
                result_msg = (
                    f"DataFrame 已保存到：{output_path}"
                    f"，工作表：'{actual_sheet_name}'，共 {len(df)} 行 {len(df.columns)} 列"
                )
            else:
                result_msg = (
                    f"DataFrame 已{'追加' if file_exists else '保存'}到：{output_path}"
                    f"，工作表：'{actual_sheet_name}'，共 {len(df)} 行 {len(df.columns)} 列"
                )
                if actual_sheet_name != sheet_name:
                    result_msg += f"（原名 '{sheet_name}' 已存在，已自动重命名保护原数据）"
            logging.info(result_msg)
            return "success", output_path, result_msg

        except PermissionError:
            error_msg = f"文件被占用或没有写入权限：{output_path}\n请关闭 Excel 后重试，或指定新的文件名。"
            logging.error(error_msg)
            return "error", "", error_msg
        except Exception as e:
            error_msg = f"保存 DataFrame 到 Excel 失败：{str(e)}"
            if "Permission denied" in str(e) or "Errno 13" in str(e):
                error_msg = f"文件被占用或没有写入权限：{output_path}\n请关闭 Excel 后重试，或指定新的文件名。"
            logging.error(error_msg)
            return "error", "", error_msg

    def _adjust_column_width(self, worksheet) -> None:
        """内部方法：自动调整工作表列宽（中文字符按2计算）"""
        for column_cells in worksheet.columns:
            max_length = 0
            column_letter = column_cells[0].column_letter
            for cell in column_cells:
                try:
                    if cell.value:
                        cell_length = sum(2 if ord(c) > 127 else 1 for c in str(cell.value))
                        if cell_length > max_length:
                            max_length = cell_length
                except Exception:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = max(adjusted_width, 10)
    # 【新增方法结束】

    
    def read_excel(self, file_path: str, sheet_name: Optional[str] = None, 
                   row_range: Optional[Tuple[int, int]] = None,
                   col_range: Optional[Tuple[str, str]] = None) -> Tuple[str, pd.DataFrame, str]:
        """
        读取Excel文件，支持指定Sheet页、行范围、列范围
        :param file_path: Excel文件绝对路径
        :param sheet_name: 工作表名称（None则读取第一个工作表）
        :param row_range: 行范围 (起始行, 结束行)，None表示全部行
        :param col_range: 列范围 (起始列, 结束列)，如 ("A", "D")，None表示全部列
        :return: (状态, DataFrame数据, 提示信息)
        """
        try:
            # 验证路径
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", pd.DataFrame(), error_msg
            
            # 读取Excel（兼容.xls和.xlsx）
            if file_path.endswith('.xlsx'):
                engine = 'openpyxl'
            else:
                engine = 'xlrd'
            
            # 读取工作表（支持工作表名模糊匹配 + 自动回退到第一个工作表）
            if sheet_name:
                # 先获取所有工作表名，尝试精确/模糊匹配
                xls = pd.ExcelFile(file_path, engine=engine)
                if sheet_name not in xls.sheet_names:
                    matched, method = find_best_match(sheet_name, xls.sheet_names)
                    if matched:
                        logging.info(f"工作表名模糊匹配：'{sheet_name}' → '{matched}'（{method}）")
                        sheet_name = matched
                    else:
                        # 工作表不存在时，自动回退到第一个工作表（普适性容错）
                        fallback_sheet = xls.sheet_names[0]
                        logging.warning(f"工作表 '{sheet_name}' 不存在，自动使用第一个工作表 '{fallback_sheet}'")
                        # 返回警告信息给用户，但继续执行
                        warning_msg = f"⚠️ 工作表 '{sheet_name}' 不存在，已自动读取工作表 '{fallback_sheet}'（可用工作表：{xls.sheet_names}）"
                        sheet_name = fallback_sheet
                        df = pd.read_excel(xls, sheet_name=sheet_name)
                        logging.info(f"成功读取Excel文件：{file_path}，工作表：{sheet_name}，数据行数：{len(df)}")
                        return "success", df, warning_msg
                df = pd.read_excel(xls, sheet_name=sheet_name)
            else:
                # 读取第一个工作表
                xls = pd.ExcelFile(file_path, engine=engine)
                sheet_name = xls.sheet_names[0]
                df = pd.read_excel(xls, sheet_name=sheet_name)
            
            # 处理行范围
            if row_range:
                start_row, end_row = row_range
                if start_row < 1:
                    start_row = 1
                if end_row > len(df):
                    end_row = len(df)
                df = df.iloc[start_row-1:end_row]
            
            # 处理列范围
            if col_range:
                start_col, end_col = col_range
                start_idx = column_index_from_string(start_col) - 1
                end_idx = column_index_from_string(end_col)
                if start_idx >= 0 and end_idx <= len(df.columns):
                    df = df.iloc[:, start_idx:end_idx]
            
            # 数据清洗：处理NaN值，保持数据类型
            df = df.replace({np.nan: None})
            
            logging.info(f"成功读取Excel文件：{file_path}，工作表：{sheet_name}，数据行数：{len(df)}")
            return "success", df, f"成功读取Excel文件，共{len(df)}行{len(df.columns)}列"
            
        except FileNotFoundError:
            error_msg = f"文件不存在：{file_path}"
            logging.error(error_msg)
            return "error", pd.DataFrame(), error_msg
        except ValueError as e:
            error_msg = f"数据解析错误：{str(e)}"
            logging.error(error_msg)
            return "error", pd.DataFrame(), error_msg
        except Exception as e:
            error_msg = f"读取Excel失败：{str(e)}"
            logging.error(error_msg)
            return "error", pd.DataFrame(), error_msg
    
    

    def calc_column_stats(self, file_path: str, columns: Union[str, List[str]], 
                         stats_type: str = "sum", sheet_name: Optional[str] = None,
                         condition: Optional[Dict[str, Any]] = None) -> Tuple[str, Union[float, Dict[str, float]], str]:
        """
        计算Excel列的统计值（求和、平均值、最大值、最小值、计数），支持多列和条件计算
        :param file_path: Excel文件路径
        :param columns: 目标列名列表或单个列名（支持字母列名如"A"或列名如"销售额"）
        :param stats_type: 统计类型（sum/mean/max/min/count）
        :param sheet_name: 工作表名称
        :param condition: 筛选条件，如{"列名": (">", 100)}
        :return: (状态, 统计结果或列名-结果字典, 提示信息)
        """
        try:
            # 读取数据
            status, df, msg = self.read_excel(file_path, sheet_name)
            if status != "success":
                return status, 0.0, msg
            
            # 处理单列或多列
            if isinstance(columns, str):
                columns = [columns]
            
            results = {}
            valid_stats_types = ["sum", "mean", "max", "min", "count"]
            if stats_type not in valid_stats_types:
                return "error", 0.0, f"不支持的统计类型：{stats_type}，仅支持 {valid_stats_types}"
            
            # 应用筛选条件
            if condition:
                mask = pd.Series([True] * len(df))
                for col, cond in condition.items():
                    if col not in df.columns:
                        # 尝试将字母列名转换为索引
                        if col.isalpha() and len(col) == 1:
                            col_idx = ord(col.upper()) - ord('A')
                            if col_idx < len(df.columns):
                                col = df.columns[col_idx]
                            else:
                                return "error", 0.0, f"列 {col} 不存在"
                        else:
                            return "error", 0.0, f"列 {col} 不存在"
                    
                    if isinstance(cond, tuple) and len(cond) == 2:
                        op, val = cond
                        if op == ">":
                            mask = mask & (df[col] > val)
                        elif op == "<":
                            mask = mask & (df[col] < val)
                        elif op == ">=":
                            mask = mask & (df[col] >= val)
                        elif op == "<=":
                            mask = mask & (df[col] <= val)
                        elif op == "==":
                            mask = mask & (df[col] == val)
                        elif op == "!=":
                            mask = mask & (df[col] != val)
                        else:
                            return "error", 0.0, f"不支持的比较运算符：{op}"
                
                df = df[mask]
                if len(df) == 0:
                    return "error", 0.0, "无满足筛选条件的数据"
            
            # 计算统计值
            for col in columns:
                # 处理字母列名
                if col.isalpha() and len(col) == 1:
                    col_idx = ord(col.upper()) - ord('A')
                    if col_idx >= len(df.columns):
                        return "error", 0.0, f"列 {col} 不存在，当前Excel仅包含 {len(df.columns)} 列"
                    col = df.columns[col_idx]
                
                if col not in df.columns:
                    # 尝试模糊匹配
                    matched, method = find_best_column_match(col, list(df.columns))
                    if matched:
                        logging.info(f"列名模糊匹配：'{col}' → '{matched}'（{method}）")
                        col = matched
                    else:
                        return "error", 0.0, f"Excel中不存在列：{col}，可用列名：{list(df.columns)}"
                
                # 剔除空值
                df_column = pd.to_numeric(df[col], errors='coerce').dropna()
                if len(df_column) == 0:
                    results[col] = 0.0
                    continue
                
                # 计算统计值
                if stats_type == "sum":
                    results[col] = round(float(df_column.sum()), 2)
                elif stats_type == "mean":
                    results[col] = round(float(df_column.mean()), 2)
                elif stats_type == "max":
                    results[col] = round(float(df_column.max()), 2)
                elif stats_type == "min":
                    results[col] = round(float(df_column.min()), 2)
                elif stats_type == "count":
                    results[col] = int(df_column.count())
            
            if len(results) == 1:
                result = list(results.values())[0]
                result_msg = f"列 {list(results.keys())[0]} {stats_type} 计算结果：{result}"
            else:
                result = results
                result_msg = f"多列 {stats_type} 计算结果：{results}"
            
            logging.info(result_msg)
            return "success", result, result_msg
            
        except Exception as e:
            error_msg = f"列统计计算失败：{str(e)}"
            logging.error(error_msg)
            return "error", 0.0, error_msg
    
    def groupby_stats(self, file_path: str, group_column: str, value_column: str,
                     stats_type: str = "sum", sheet_name: Optional[str] = None) -> Tuple[str, Union[pd.DataFrame, Dict], str]:
        """
        分组统计数据（如：按部门统计销售额总和）
        :param file_path: Excel文件路径
        :param group_column: 分组列名（如"部门"）
        :param value_column: 数值列名（如"销售额"）
        :param stats_type: 统计类型（sum/mean/max/min/count）
        :param sheet_name: 工作表名称
        :return: (状态, 统计结果DataFrame或字典, 提示信息)
        """
        try:
            # 读取数据
            status, df, msg = self.read_excel(file_path, sheet_name)
            if status != "success":
                return status, {}, msg
            
            # 列名检查：支持模糊匹配
            if group_column not in df.columns:
                matched, method = find_best_column_match(group_column, list(df.columns))
                if matched:
                    logging.info(f"列名模糊匹配：'{group_column}' → '{matched}'（{method}）")
                    group_column = matched
                else:
                    return "error", {}, f"分组列 '{group_column}' 不存在，可用列名：{list(df.columns)}"
            if value_column not in df.columns:
                matched, method = find_best_column_match(value_column, list(df.columns))
                if matched:
                    logging.info(f"列名模糊匹配：'{value_column}' → '{matched}'（{method}）")
                    value_column = matched
                else:
                    return "error", {}, f"数值列 '{value_column}' 不存在，可用列名：{list(df.columns)}"

            # 智能参数自检：如果 group_column == value_column，尝试自动修正
            if group_column == value_column:
                logging.warning(f"groupby_stats 参数检测：group_column 和 value_column 都是 '{group_column}'，尝试自动修正")
                # 策略：找到第一个非数值列（通常是分类列/分组列）
                for col in df.columns:
                    if col == value_column:
                        continue
                    if df[col].dtype == 'object' or col not in [value_column]:
                        # 检查该列是否是分类列（唯一值数量较少）
                        unique_count = df[col].nunique()
                        if unique_count < len(df) * 0.5:  # 唯一值少于50%的行数，大概率是分类列
                            old_group = group_column
                            group_column = col
                            logging.info(f"自动修正：group_column '{old_group}' → '{col}'（检测到分类列）")
                            break
                # 如果没找到合适的分组列，报错
                if group_column == value_column:
                    return "error", {}, f"分组列和统计列不能相同（'{value_column}'），请指定不同的列"

            # 验证统计类型
            valid_stats_types = ["sum", "mean", "max", "min", "count"]
            if stats_type not in valid_stats_types:
                return "error", {}, f"不支持的统计类型：{stats_type}，仅支持 {valid_stats_types}"
            
            # 分组统计
            grouped = df.groupby(group_column)[value_column]
            
            if stats_type == "sum":
                result = grouped.sum()
            elif stats_type == "mean":
                result = grouped.mean()
            elif stats_type == "max":
                result = grouped.max()
            elif stats_type == "min":
                result = grouped.min()
            elif stats_type == "count":
                result = grouped.count()
            
            # 转换为字典格式，便于使用
            result_dict = result.to_dict()
            result_msg = f"分组统计成功：按 '{group_column}' 统计 '{value_column}' 的 {stats_type}"
            
            logging.info(f"{result_msg}，结果：{result_dict}")
            return "success", result_dict, result_msg
            
        except Exception as e:
            error_msg = f"分组统计失败：{str(e)}"
            logging.error(error_msg)
            return "error", {}, error_msg



    def filter_data(self, file_path: str, filter_conditions: Dict[str, Union[str, int, float, Tuple[str, Any]]],
                   sheet_name: Optional[str] = None) -> Tuple[str, str, str]:
        """
        按条件筛选Excel数据，结果写入原文件的新工作表
        :param file_path: 输入Excel路径
        :param filter_conditions: 筛选条件字典
        :param sheet_name: 工作表名称
        :return: (状态, 文件路径, 提示信息)
        """
        try:
            # 读取数据
            status, df, msg = self.read_excel(file_path, sheet_name)
            if status != "success":
                return status, "", msg
            
            # 构建筛选逻辑
            mask = pd.Series([True] * len(df))
            for col, cond in filter_conditions.items():
                # 检查列是否存在
                if col not in df.columns:
                    # 尝试将字母列名转换为索引
                    if col.isalpha() and len(col) == 1:
                        col_idx = ord(col.upper()) - ord('A')
                        if col_idx < len(df.columns):
                            col = df.columns[col_idx]
                        else:
                            return "error", "", f"筛选条件中列 {col} 不存在"
                    else:
                        # 尝试模糊匹配
                        matched, method = find_best_column_match(col, list(df.columns))
                        if matched:
                            logging.info(f"列名模糊匹配：'{col}' → '{matched}'（{method}）")
                            # 用匹配到的列名重建filter_conditions
                            filter_conditions[matched] = filter_conditions.pop(col)
                            col = matched
                        else:
                            return "error", "", f"筛选条件中列 {col} 不存在，可用列名：{list(df.columns)}"
                
                # 处理条件
                if isinstance(cond, tuple) and len(cond) == 2:
                    # 元组形式：(">", 85)、("<=", 100) 等
                    op, val = cond
                    if op == ">":
                        mask = mask & (df[col] > val)
                    elif op == "<":
                        mask = mask & (df[col] < val)
                    elif op == ">=":
                        mask = mask & (df[col] >= val)
                    elif op == "<=":
                        mask = mask & (df[col] <= val)
                    elif op == "!=":
                        mask = mask & (df[col] != val)
                    else:
                        return "error", "", f"不支持的比较运算符：{op}"
                elif isinstance(cond, str):
                    # 【新增】自动解析字符串形式的比较条件，如 ">85"、"<100"、">=60"
                    # 模型经常生成 conditions = {"KPI得分": ">85"} 而非正确的 (">", 85) 元组格式
                    import re
                    m = re.match(r'^(>=|<=|!=|>|<)(.+)$', str(cond))
                    if m:
                        op, val_str = m.group(1), m.group(2).strip()
                        try:
                            val = int(val_str)
                        except ValueError:
                            try:
                                val = float(val_str)
                            except ValueError:
                                val = val_str  # 保留为字符串，如 ">abc"
                        if op == ">":
                            mask = mask & (df[col] > val)
                        elif op == "<":
                            mask = mask & (df[col] < val)
                        elif op == ">=":
                            mask = mask & (df[col] >= val)
                        elif op == "<=":
                            mask = mask & (df[col] <= val)
                        elif op == "!=":
                            mask = mask & (df[col] != val)
                        logging.info(f"自动解析字符串条件：'{col}' {op} {val}")
                    else:
                        # 纯字符串 → 精确匹配
                        mask = mask & (df[col] == cond)
                elif isinstance(cond, (int, float)):
                    # 数字 → 精确匹配
                    mask = mask & (df[col] == cond)
                else:
                    return "error", "", f"筛选条件格式错误：{col}={cond}"
            
            # 执行筛选
            filtered_df = df[mask].reset_index(drop=True)
            if len(filtered_df) == 0:
                return "error", "", "无满足筛选条件的数据"
            
            # 写入原文件的新工作表（不新建文件）
            actual_sheet = write_df_to_new_sheet(file_path, filtered_df, "筛选结果")
            
            result_msg = f"筛选完成，已写入 '{file_path}' 的新工作表 '{actual_sheet}'，共 {len(filtered_df)} 行"
            logging.info(result_msg)
            return "success", file_path, result_msg
            
        except Exception as e:
            error_msg = f"数据筛选失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    
    def find_column_by_value(self, file_path: str, target_value: str, 
                            sheet_name: Optional[str] = None) -> Tuple[str, List[str], str]:
        """
        查找包含特定值的列名（用于智能匹配用户意图）
        :param file_path: Excel文件路径
        :param target_value: 要查找的值（如"华东区"）
        :param sheet_name: 工作表名称
        :return: (状态, 匹配的列名列表, 提示信息)
        
        智能匹配说明：
            - 精确匹配："智能手机" in df["产品名称"].values → 命中
            - 关键词提取："库存状态为不足" → 提取"不足" → 匹配成功
            - 子串匹配："不足" in df["库存状态"].values → 命中
        """
        try:
            # 读取数据
            status, df, msg = self.read_excel(file_path, sheet_name)
            if status != "success":
                return status, [], msg
            
            matching_columns = []
            for col in df.columns:
                # 检查该列是否包含目标值
                if target_value in df[col].values:
                    matching_columns.append(col)
            
            if matching_columns:
                result_msg = f"找到包含'{target_value}'的列: {matching_columns}"
                logging.info(result_msg)
                return "success", matching_columns, result_msg
            
            # 【新增】精确匹配失败时，尝试智能提取关键词再匹配
            # 场景：用户说"库存状态为不足"，模型传入 filter_by_value(path, "库存状态为不足")
            # 实际列值是 "不足"，需要从短语中提取核心词
            matched_col = None
            matched_val = None
            
            # 策略1：从目标短语中提取可能的值（去除常见介词/动词前缀）
            import re
            patterns = [
                r'(?:为|是|等于|属于)[的]*(.+)$',   # "库存状态为不足" → "不足"，"部门是华东" → "华东"
                r'的(.+)$',                          # "产品的手机" → "手机"
            ]
            extracted_keywords = []
            for pattern in patterns:
                m = re.search(pattern, target_value)
                if m:
                    keyword = m.group(1).strip()
                    if keyword and keyword != target_value:
                        extracted_keywords.append(keyword)
            
            # 策略2：目标短语本身作为子串去匹配列值
            if len(target_value) <= 10:
                extracted_keywords.append(target_value)
            
            # 用提取的关键词去匹配列值
            for keyword in extracted_keywords:
                for col in df.columns:
                    if df[col].dtype == 'object':
                        for val in df[col].dropna().unique():
                            val_str = str(val)
                            if keyword in val_str or val_str in keyword:
                                matched_col = col
                                matched_val = val_str  # 使用实际数据中的值
                                break
                    if matched_col:
                        break
                if matched_col:
                    break
            
            if matched_col:
                result_msg = f"智能匹配：从'{target_value}'中提取'{matched_val}'，在列'{matched_col}'中找到"
                logging.info(result_msg)
                # 返回特殊格式：列名后面用 ||| 分隔附带实际值，供 filter_by_value 解析
                return "success", [f"{matched_col}|||{matched_val}"], result_msg
            
            result_msg = f"未找到包含'{target_value}'的列"
            logging.warning(result_msg)
            return "error", [], result_msg
            
        except Exception as e:
            error_msg = f"查找列失败：{str(e)}"
            logging.error(error_msg)
            return "error", [], error_msg
    
    def filter_by_value(self, file_path: str, target_value: str,
                       sheet_name: Optional[str] = None,
                       output_path: Optional[str] = None) -> Tuple[str, str, str]:
        """
        智能筛选：支持两种模式
          1. 比较表达式模式（自动检测）：
             target_value 以比较运算符开头（>、<、>=、<=、!=）+ 数字
             → 自动视为 列名 + 条件，直接调用 filter_data
             示例：">1000000"、"销售额大于1000000"、"KPI得分>=85"
          2. 精确值模式（原有逻辑）：
             target_value 是具体值，自动查找包含该值的列
             示例："智能手机"、"华东区"

        :param file_path: Excel文件路径
        :param target_value: 要筛选的值或条件
        :param sheet_name: 工作表名称
        :param output_path: 输出文件路径（可选，不提供则自动生成）
        :return: (状态, 输出文件路径, 提示信息)
        """
        try:
            # ── 前置检测：sheet_name 参数实际是比较表达式 ───────────────
            # 场景：模型生成了 filter_by_value(path, "销售额", ">1000000")
            # 实际意图是 filter_data(path, {"销售额": (">", 1000000)})
            # 此时 sheet_name 被误传为 ">1000000"，target_value 是列名 "销售额"
            if sheet_name and re.match(r'^(>=|<=|!=|>|<)\s*-?\d+\.?\d*\s*$', sheet_name):
                # 自动修正：target_value 实为列名，sheet_name 实为条件
                col_name = target_value
                cond_str = sheet_name

                # 解析条件
                m = re.match(r'^(>=|<=|!=|>|<)\s*(-?\d+\.?\d*)\s*$', cond_str)
                if m:
                    op, num_str = m.group(1), m.group(2)
                    value = int(num_str) if '.' not in num_str else float(num_str)

                    # 验证列名
                    status, df, msg = self.read_excel(file_path, None)
                    if status != "success":
                        return status, "", msg

                    if col_name not in df.columns:
                        matched_col, method = find_best_column_match(col_name, list(df.columns))
                        if matched_col:
                            col_name = matched_col
                            logging.info(f"filter_by_value 参数修正：列名 '{target_value}' → '{col_name}'")
                        else:
                            return "error", "", f"列 '{col_name}' 不存在，可用列名：{list(df.columns)}"

                    filter_conditions = {col_name: (op, value)}
                    logging.info(f"filter_by_value 参数自动修正：检测到 sheet_name 是比较表达式，转为 filter_data('{col_name}' {op} {value})")

                    return self.filter_data(file_path, filter_conditions)

            # ── 模式1：检测比较表达式 ─────────────────────────────────
            # 匹配模式：
            #   ">1000000"           → 列名需从上下文推断（无明确列名时，匹配数值列中满足条件的）
            #   "销售额>1000000"     → 列名="销售额", 条件=(">", 1000000)
            #   "销售额 大于 1000000"→ 列名="销售额", 条件=(">", 1000000)
            #   "KPI得分>=85"        → 列名="KPI得分", 条件=(">=", 85)
            comparison_re = re.compile(
                r'^([^><=!0-9\s][^><=!]*?)'          # 列名：非运算符开头的中文/英文，惰性匹配
                r'\s*(>=|<=|!=|>|<|大于等于|小于等于|不等于|大于|小于|为|是|等于)'  # 运算符
                r'\s*(-?\d+\.?\d*)\s*$'               # 数值
            )
            pure_op_re = re.compile(
                r'^(>=|<=|!=|>|<)\s*(-?\d+\.?\d*)\s*$'  # 纯运算符+数字（无列名）
            )

            matched = comparison_re.match(target_value) or pure_op_re.match(target_value)

            if matched:
                groups = matched.groups()

                # 提取列名
                if len(groups) == 3 and groups[0]:
                    col_name = groups[0].strip()
                elif len(groups) == 2:
                    # 纯运算符格式（如 ">1000000"），列名需要从文件中查找数值列
                    col_name = None
                else:
                    col_name = None

                # 提取运算符
                op_str = groups[1] if len(groups) >= 2 else '>'
                op_map = {
                    '>': '>', '>=': '>=', '<': '<', '<=': '<=', '!=': '!=',
                    '大于': '>', '小于': '<', '等于': '=', '是': '=',
                    '大于等于': '>=', '小于等于': '<=', '不等于': '!=',
                }
                op = op_map.get(op_str, '>')

                # 提取数值
                num_str = groups[-1].strip()
                try:
                    value = int(num_str) if '.' not in num_str else float(num_str)
                except ValueError:
                    value = num_str

                # 读取数据获取列名
                status, df, msg = self.read_excel(file_path, sheet_name)
                if status != "success":
                    return status, "", msg

                # 若无明确列名，自动找第一个能转换为数值的列
                if not col_name:
                    for c in df.columns:
                        if pd.api.types.is_numeric_dtype(df[c]):
                            col_name = c
                            break
                    if not col_name:
                        return "error", "", f"未指定筛选列名，且未找到数值列。请指定列名，如'销售额>1000000'"

                # 模糊匹配列名
                if col_name not in df.columns:
                    matched_col, method = find_best_column_match(col_name, list(df.columns))
                    if matched_col:
                        logging.info(f"filter_by_value 列名模糊匹配：'{col_name}' → '{matched_col}'（{method}）")
                        col_name = matched_col
                    else:
                        return "error", "", f"列 '{col_name}' 不存在，可用列名：{list(df.columns)}"

                # 构建条件并调用 filter_data
                filter_conditions = {col_name: (op, value)}
                logging.info(f"filter_by_value 比较模式：'{col_name}' {op} {value}")

                status, result_path, msg = self.filter_data(
                    file_path, filter_conditions, sheet_name)

                if status == "success":
                    result_msg = f"智能筛选成功：'{col_name}' {op} {value}，已保存到 {result_path}"
                    return "success", result_path, result_msg
                else:
                    return status, result_path, msg

            # ── 模式2：精确值匹配（原有逻辑）──────────────────────────

            # 步骤1: 查找包含目标值的列
            status, matching_columns, msg = self.find_column_by_value(file_path, target_value, sheet_name)
            if status != "success" or not matching_columns:
                return "error", "", f"未找到包含'{target_value}'的列，无法筛选"
            
            # 步骤2: 解析匹配结果，提取列名和实际值
            first_match = matching_columns[0]
            if "|||" in first_match:
                # 智能匹配格式："列名|||实际值"
                target_column, actual_value = first_match.split("|||", 1)
            else:
                # 精确匹配格式：直接就是列名
                target_column = first_match
                actual_value = target_value
            
            filter_conditions = {target_column: actual_value}
            
            # 步骤3: 调用 filter_data 执行筛选
            status, result_path, msg = self.filter_data(file_path, filter_conditions, sheet_name)
            
            if status == "success":
                # 添加说明信息
                result_msg = f"智能筛选成功：在'{target_column}'列找到'{target_value}'，已保存到 {result_path}"
                logging.info(result_msg)
                return "success", result_path, result_msg
            else:
                return status, result_path, msg
                
        except Exception as e:
            error_msg = f"智能筛选失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    
    def modify_cell_format(self, file_path: str, cell_range: str, 
                          font_name: str = "微软雅黑", font_size: int = 11,
                          font_color: str = "000000", font_bold: bool = False,
                          bg_color: str = "FFFFFF", border: bool = True,
                          alignment: str = "center", sheet_name: Optional[str] = None,
                          auto_adjust: bool = True) -> Tuple[str, str, str]:
        """
        修改Excel单元格格式，支持字体、颜色、背景、边框、对齐方式，可自动调整行高列宽
        :param file_path: 输入Excel路径
        :param cell_range: 单元格范围（如"A1:A10"、"B2:D5"）
        :param font_name: 字体名称
        :param font_size: 字号
        :param font_color: 字体颜色（十六进制）
        :param font_bold: 是否加粗
        :param bg_color: 背景色（十六进制）
        :param border: 是否添加边框
        :param alignment: 对齐方式（left/center/right）
        :param sheet_name: 工作表名称
        :param auto_adjust: 是否自动调整行高列宽
        :return: (状态, 新文件路径, 提示信息)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg
            
            if not file_path.endswith('.xlsx'):
                return "error", "", "仅支持.xlsx格式文件的样式修改"
            
            # 加载工作簿，直接在原文件上修改
            wb = load_workbook(file_path)
            ws = wb[sheet_name] if sheet_name else wb.active
            
            # 定义样式
            font = Font(name=font_name, size=font_size, color=font_color, bold=font_bold)
            fill = PatternFill(start_color=bg_color, end_color=bg_color, fill_type="solid")
            
            if border:
                border_style = Border(
                    left=Side(style='thin'), right=Side(style='thin'),
                    top=Side(style='thin'), bottom=Side(style='thin')
                )
            else:
                border_style = Border()
            
            # 对齐方式
            align_map = {
                "left": Alignment(horizontal='left', vertical='center'),
                "center": Alignment(horizontal='center', vertical='center'),
                "right": Alignment(horizontal='right', vertical='center')
            }
            alignment_style = align_map.get(alignment, Alignment(horizontal='center', vertical='center'))
            
            # 应用样式到单元格范围
            for row in ws[cell_range]:
                for cell in row:
                    cell.font = font
                    cell.fill = fill
                    cell.border = border_style
                    cell.alignment = alignment_style
            
            # 自动调整行高列宽
            if auto_adjust:
                # 调整行高
                for row in ws[cell_range]:
                    for cell in row:
                        if cell.value:
                            # 根据内容长度调整行高
                            content_length = len(str(cell.value))
                            current_height = ws.row_dimensions[cell.row].height
                            if current_height is None or current_height < 15:
                                ws.row_dimensions[cell.row].height = min(15 + (content_length // 50) * 5, 50)
                
                # 调整列宽
                for column_cells in ws.columns:
                    max_length = 0
                    column = column_cells[0].column_letter
                    for cell in column_cells:
                        try:
                            if cell.value:
                                cell_length = len(str(cell.value))
                                if cell_length > max_length:
                                    max_length = cell_length
                        except:
                            pass
                    adjusted_width = min(max_length + 2, 50)
                    ws.column_dimensions[column].width = adjusted_width
            
            # 保存文件（直接覆盖原文件）
            wb.save(file_path)
            wb.close()
            
            target_sheet = sheet_name or ws.title
            result_msg = f"单元格格式修改完成，已保存到 '{file_path}' 的工作表 '{target_sheet}'，修改范围：{cell_range}"
            logging.info(result_msg)
            return "success", file_path, result_msg
            
        except Exception as e:
            error_msg = f"格式修改失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    
    def generate_chart(self, data, x_col: str, y_col: Union[str, List[str]], 
                      chart_type: str = "bar", sheet_name: Optional[str] = None,
                      chart_title: str = "", chart_position: str = "A1",
                      custom_style: Optional[Dict] = None,
                      output_file: Optional[str] = None) -> Tuple[str, str, str]:
        """
        基于数据生成图表，默认写入原文件的新工作表
        支持两种输入方式：
          1. data 为 .xlsx 文件路径(str) → 读取文件中的数据，图表写入该文件的新sheet
          2. data 为 dict 或 DataFrame → 直接用该数据生成图表
             - 如果提供了 output_file，图表写入该文件的新sheet
             - 如果未提供 output_file，在当前目录生成 chart_{type}.xlsx
        :param data: 文件路径(str)、dict、或 DataFrame
        :param x_col: X轴数据列名
        :param y_col: Y轴数据列名或列表
        :param chart_type: 图表类型（bar/line/pie/scatter）
        :param sheet_name: 工作表名称（仅data为文件路径时有效，指定从哪个sheet读取数据）
        :param chart_title: 图表标题
        :param chart_position: 图表插入位置（如"A10"）
        :param custom_style: 自定义样式
        :param output_file: 指定图表保存的目标文件路径（默认None，文件路径输入时自动写入原文件）
        :return: (状态, 文件路径, 提示信息)
        """
        try:
            # 判断输入类型：文件路径 vs 数据
            is_data_input = False
            target_file = output_file  # 图表最终写入的目标文件

            if isinstance(data, dict):
                # dict 输入：如 {'华东': 223998449, '华北': 256126034, ...}
                is_data_input = True
                if isinstance(y_col, str):
                    df = pd.DataFrame(list(data.items()), columns=[x_col, y_col])
                else:
                    df = pd.DataFrame(list(data.items()), columns=[x_col, y_col[0]])
                if not target_file:
                    target_file = os.path.join(os.getcwd(), f"chart_{chart_type}.xlsx")
            elif isinstance(data, pd.DataFrame):
                # DataFrame 输入
                is_data_input = True
                df = data
                if not target_file:
                    target_file = os.path.join(os.getcwd(), f"chart_{chart_type}.xlsx")

            # 【新增】对 X 轴列进行智能排序，避免图表坐标轴乱序
            # 场景：groupby_stats 返回 dict 无序，如 {'三月':100, '一月':200, '二月':150}
            def _natural_sort_key(val):
                """自然排序key：支持阿拉伯数字和中文数字"""
                import re
                val_str = str(val)
                # 1. 尝试阿拉伯数字前缀，如 "1月" → 1, "12号" → 12
                m = re.match(r'^(\d+)', val_str)
                if m:
                    return (0, int(m.group(1)), val_str)
                # 2. 尝试中文数字前缀，如 "一月" → 1, "十二月" → 12, "十一月" → 11
                cn_num_map = {'一':1,'二':2,'三':3,'四':4,'五':5,'六':6,'七':7,'八':8,'九':9,'十':10,
                              '十一':11,'十二':12,'十三':13,'十四':14,'十五':15,
                              '十六':16,'十七':17,'十八':18,'十九':19,'二十':20}
                # 先匹配两位中文数字（十一、十二...），再匹配一位
                for cn, num in sorted(cn_num_map.items(), key=lambda x: -len(x[0])):
                    if val_str.startswith(cn):
                        return (0, num, val_str)
                return (1, 0, val_str)

            if is_data_input:
                # 数据输入（dict/DataFrame）：对 X 轴列智能排序
                if x_col in df.columns:
                    df = df.sort_values(by=x_col, key=lambda col: col.map(_natural_sort_key))
            else:
                # 文件路径输入：读取数据
                valid, error_msg = validate_file_path(data, self.supported_ext)
                if not valid:
                    return "error", "", error_msg
                
                if not data.endswith('.xlsx'):
                    return "error", "", "仅支持.xlsx格式文件的图表生成"
                
                # 读取数据
                status, df, msg = self.read_excel(data, sheet_name)
                if status != "success":
                    return status, "", msg
                # 文件路径输入时，默认写入原文件
                if not target_file:
                    target_file = data
            
            # 处理单列或多列
            if isinstance(y_col, str):
                y_cols = [y_col]
            else:
                y_cols = y_col
            
            # 智能推断空列名（文件路径输入时，自动选择合适的列）
            if not is_data_input:
                if not x_col or x_col not in df.columns:
                    # 自动选第一个非数值列作为 X 轴（通常是分类列）
                    auto_x = None
                    for c in df.columns:
                        if not pd.api.types.is_numeric_dtype(df[c]):
                            auto_x = c
                            break
                    if auto_x:
                        if x_col:
                            logging.info(f"列名 '{x_col}' 未匹配，自动推断 X 轴列: '{auto_x}'")
                        else:
                            logging.info(f"X 轴列未指定，自动推断: '{auto_x}'")
                        x_col = auto_x
                    elif len(df.columns) >= 1:
                        x_col = df.columns[0]
                        logging.info(f"未找到分类列，使用第一列作为 X 轴: '{x_col}'")
                
                if not y_cols or (len(y_cols) == 1 and not y_cols[0]):
                    # 自动选第一个数值列作为 Y 轴
                    auto_y = None
                    for c in df.columns:
                        if c != x_col and pd.api.types.is_numeric_dtype(df[c]):
                            auto_y = c
                            break
                    if auto_y:
                        logging.info(f"Y 轴列未指定，自动推断: '{auto_y}'")
                        y_cols = [auto_y]
                    elif len(df.columns) >= 2:
                        y_cols = [df.columns[1]]
                        logging.info(f"未找到数值列，使用第二列作为 Y 轴: '{y_cols[0]}'")
            
            # 检查列是否存在（支持模糊匹配）
            cols_to_check = [x_col] + y_cols
            resolved_cols = []
            for col in cols_to_check:
                if col not in df.columns:
                    matched, method = find_best_column_match(col, list(df.columns))
                    if matched:
                        logging.info(f"列名模糊匹配：'{col}' → '{matched}'（{method}）")
                        resolved_cols.append(matched)
                    else:
                        return "error", "", f"图表数据列 {col} 不存在，可用列名：{list(df.columns)}"
                else:
                    resolved_cols.append(col)
            # 替换为匹配后的列名
            x_col = resolved_cols[0]
            y_cols = resolved_cols[1:]
            
            # 如果是数据输入，需要先将数据写入目标文件的新sheet
            if is_data_input:
                if os.path.exists(target_file):
                    # 目标文件已存在，追加新sheet
                    actual_sheet = write_df_to_new_sheet(target_file, df, "图表数据")
                else:
                    # 目标文件不存在，创建新文件
                    status, _, msg = self.save_df_to_excel(df, target_file, sheet_name="图表数据")
                    if status != "success":
                        return "error", "", f"保存图表数据失败：{msg}"
                    actual_sheet = "图表数据"
            else:
                # 文件路径输入：将数据写入原文件的新sheet（只写入图表所需的列）
                # 【用户要求】所有处理结果统一保存在"处理结果"工作表中
                chart_sheet_name = "处理结果"
                actual_sheet = write_df_to_new_sheet(target_file, df[[x_col] + y_cols], chart_sheet_name)
            
            # 加载工作簿
            wb = load_workbook(target_file)
            ws = wb[actual_sheet]
            
            # 准备图表数据（基于写入的sheet）
            data_df = df[[x_col] + y_cols].dropna()
            if len(data_df) < 2:
                return "error", "", "生成图表需要至少2组非空数据"
            
            # 创建图表
            if chart_type == "bar":
                chart = BarChart()
                chart.type = "col"  # 柱状图
                chart.grouping = "clustered"
                chart.overlap = 10
            elif chart_type == "line":
                chart = LineChart()
                chart.smooth = True  # 平滑曲线
            elif chart_type == "pie":
                if len(y_cols) > 1:
                    return "error", "", "饼图仅支持单Y轴数据列"
                chart = PieChart()
                y_ref = Reference(ws, min_col=df.columns.get_loc(y_cols[0]) + 1, 
                                 min_row=1, max_row=len(data_df)+1)
                x_ref = Reference(ws, min_col=df.columns.get_loc(x_col) + 1,
                                 min_row=2, max_row=len(data_df)+1)
                chart.add_data(y_ref, titles_from_data=True)
                chart.set_categories(x_ref)
                chart.dataLabels = DataLabelList()
                chart.dataLabels.showVal = True
                chart.dataLabels.showCatName = True
            elif chart_type == "scatter":
                from openpyxl.chart import ScatterChart, Series
                chart = ScatterChart()
                chart.style = 13
                chart.x_axis.title = x_col
                chart.y_axis.title = y_cols[0] if len(y_cols) == 1 else "Y轴"
            else:
                return "error", "", f"不支持的图表类型：{chart_type}，仅支持 bar/line/pie/scatter"
            
            # 设置图表标题
            if chart_title:
                chart.title = chart_title
            else:
                if len(y_cols) == 1:
                    chart.title = f"{y_cols[0]} vs {x_col}"
                else:
                    chart.title = "多数据对比图表"
            
            # 添加数据系列（非饼图）
            if chart_type != "pie":
                for i, y_col_name in enumerate(y_cols):
                    y_ref = Reference(ws, min_col=df.columns.get_loc(y_col_name) + 1,
                                     min_row=1, max_row=len(data_df)+1)
                    x_ref = Reference(ws, min_col=df.columns.get_loc(x_col) + 1,
                                     min_row=2, max_row=len(data_df)+1)
                    
                    if chart_type == "scatter":
                        series = Series(y_ref, x_ref, title=y_col_name)
                        chart.series.append(series)
                    else:
                        if i == 0:
                            chart.add_data(y_ref, titles_from_data=True)
                            chart.set_categories(x_ref)
                        else:
                            chart.add_data(y_ref, titles_from_data=True)
            
            # 设置坐标轴标签
            if chart_type not in ["pie", "scatter"]:
                chart.x_axis.title = x_col
                if len(y_cols) == 1:
                    chart.y_axis.title = y_cols[0]
            
            # 应用自定义样式
            if custom_style:
                if "width" in custom_style:
                    chart.width = custom_style["width"]
                else:
                    chart.width = 15
                
                if "height" in custom_style:
                    chart.height = custom_style["height"]
                else:
                    chart.height = 10
                
                if "style" in custom_style:
                    chart.style = custom_style["style"]
                else:
                    chart.style = 10
                
                if "legend_position" in custom_style:
                    chart.legend.position = custom_style["legend_position"]
            else:
                chart.width = 15
                chart.height = 10
                chart.style = 10
            
            # 插入图表到新sheet
            ws.add_chart(chart, chart_position)
            
            # 保存文件
            wb.save(target_file)
            wb.close()
            
            result_msg = f"图表生成完成，已写入 '{target_file}' 的工作表 '{actual_sheet}'"
            logging.info(result_msg)
            return "success", target_file, result_msg
            
        except Exception as e:
            error_msg = f"图表生成失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg

    def export_chart_as_image(self, data, x_col: str, y_col: str,
                              chart_type: str = "bar", chart_title: str = "",
                              output_image: Optional[str] = None,
                              sheet_name: Optional[str] = None) -> Tuple[str, str, str]:
        """
        将Excel数据生成图表并导出为图片文件（PNG格式）
        用于跨引擎协作：Excel图表→Word/PPT图片插入
        :param data: 文件路径(str)、dict、或 DataFrame
        :param x_col: X轴数据列名
        :param y_col: Y轴数据列名
        :param chart_type: 图表类型（bar/line/pie/scatter）
        :param chart_title: 图表标题（可选）
        :param output_image: 输出图片路径（可选，默认在Excel同目录生成 chart_{type}.png）
        :param sheet_name: 当data是文件路径时，指定读取的工作表名
        :return: (状态, 图片文件路径, 提示信息)

        示例：
            status, img_path, msg = excel_engine.export_chart_as_image(
                "sales.xlsx", x_col="部门", y_col="销售额", chart_type="bar",
                output_image="sales_chart.png"
            )
        """
        try:
            import matplotlib
            matplotlib.use('Agg')  # 无头模式，不弹出窗口
            import matplotlib.pyplot as plt

            # 配置中文字体
            plt.rcParams['font.sans-serif'] = ['SimHei', 'Microsoft YaHei', 'WenQuanYi Micro Hei']
            plt.rcParams['axes.unicode_minus'] = False

            # 获取DataFrame
            is_file_input = isinstance(data, str)
            if is_file_input:
                valid, error_msg = validate_file_path(data, self.supported_ext)
                if not valid:
                    return "error", "", error_msg
                status, df, msg = self.read_excel(data, sheet_name)
                if status != "success":
                    return "error", "", msg
            elif isinstance(data, pd.DataFrame):
                df = data
            elif isinstance(data, dict):
                df = pd.DataFrame(data)
            else:
                return "error", "", f"不支持的数据类型：{type(data)}"

            # 检查列是否存在
            if x_col not in df.columns:
                return "error", "", f"X轴列 '{x_col}' 不存在，可用列：{list(df.columns)}"
            if y_col not in df.columns:
                return "error", "", f"Y轴列 '{y_col}' 不存在，可用列：{list(df.columns)}"

            # 准备数据
            plot_df = df[[x_col, y_col]].dropna()
            if len(plot_df) < 2:
                return "error", "", "生成图表需要至少2组非空数据"

            # 确定输出路径
            if not output_image:
                if is_file_input:
                    base_dir = os.path.dirname(data)
                    base_name = os.path.splitext(os.path.basename(data))[0]
                    output_image = os.path.join(base_dir, f"{base_name}_{chart_type}_chart.png")
                else:
                    output_image = f"chart_{chart_type}.png"

            # 创建图表
            fig, ax = plt.subplots(figsize=(10, 6))

            if chart_type == "bar":
                ax.bar(plot_df[x_col].astype(str), plot_df[y_col], color='#4472C4', edgecolor='white')
                ax.set_ylabel(y_col)
            elif chart_type == "line":
                ax.plot(plot_df[x_col].astype(str), plot_df[y_col], marker='o', color='#4472C4', linewidth=2)
                ax.set_ylabel(y_col)
            elif chart_type == "pie":
                ax.pie(plot_df[y_col], labels=plot_df[x_col].astype(str), autopct='%1.1f%%',
                       startangle=90, colors=plt.cm.Set3.colors)
            elif chart_type == "scatter":
                ax.scatter(plot_df[x_col], plot_df[y_col], color='#4472C4', s=60)
                ax.set_xlabel(x_col)
                ax.set_ylabel(y_col)

            if chart_title:
                ax.set_title(chart_title, fontsize=14)

            ax.set_xlabel(x_col)
            plt.xticks(rotation=45, ha='right')
            plt.tight_layout()
            plt.savefig(output_image, dpi=150, bbox_inches='tight')
            plt.close(fig)

            result_msg = f"图表已导出为图片：{output_image}"
            logging.info(result_msg)
            return "success", output_image, result_msg

        except Exception as e:
            error_msg = f"图表导出失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg

    def create_test_excel(self, file_path: str = "test_excel.xlsx") -> Tuple[str, str, str]:
        """
        创建测试用的Excel文件，包含示例数据（仅供测试使用）
        :param file_path: 输出文件路径
        :return: (状态, 文件路径, 提示信息)
        """
        try:
            # 创建示例数据
            data = {
                '部门': ['销售部', '销售部', '技术部', '技术部', '人事部', '人事部'],
                '员工姓名': ['张三', '李四', '王五', '赵六', '钱七', '孙八'],
                '预算': [10000, 8500, 12000, 9500, 7000, 8000],
                '实际支出': [9800, 8200, 11500, 9200, 6900, 7800],
                '完成率': [0.98, 0.96, 0.96, 0.97, 0.99, 0.98]
            }
            
            df = pd.DataFrame(data)
            
            # 使用openpyxl引擎保存，确保格式正确
            with pd.ExcelWriter(file_path, engine='openpyxl') as writer:
                df.to_excel(writer, index=False, sheet_name='Sheet1')
                
                # 获取工作簿和工作表以设置列宽
                workbook = writer.book
                worksheet = writer.sheets['Sheet1']
                
                # 设置列宽
                for column_cells in worksheet.columns:
                    length = max(len(str(cell.value)) for cell in column_cells)
                    worksheet.column_dimensions[column_cells[0].column_letter].width = length + 2
            
            logging.info(f"测试Excel文件创建成功：{file_path}")
            return "success", file_path, f"测试Excel文件创建成功：{file_path}"
        except Exception as e:
            error_msg = f"创建测试Excel文件失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 新增：流式读取Excel方法 ========================
    @performance_counter
    def read_excel_streaming(self, file_path: str, sheet_name: Optional[str] = None, 
                            chunk_size: int = 1000) -> Tuple[str, List[pd.DataFrame], str]:
        """
        流式读取Excel大文件，避免一次性加载整个文件到内存
        使用openpyxl的read_only模式，适合处理大型Excel文件
        :param file_path: Excel文件路径
        :param sheet_name: 工作表名称，None表示第一个工作表
        :param chunk_size: 分块大小，每块加载的行数
        :return: (状态, DataFrame列表, 提示信息)
        """
        try:
            # 检查是否启用流式处理
            if not perf_config.streaming_enabled:
                return self.read_excel(file_path, sheet_name)
            
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", [], error_msg
            
            if not file_path.endswith('.xlsx'):
                return "error", [], "流式读取仅支持.xlsx格式"
            
            # 使用openpyxl的read_only模式流式读取
            wb = openpyxl_load_workbook(file_path, read_only=True, data_only=True)
            ws = wb[sheet_name] if sheet_name else wb.active
            
            data_chunks = []
            current_chunk = []
            headers = None
            
            # 逐行读取数据，避免一次性加载所有行
            for i, row in enumerate(ws.iter_rows(values_only=True), 1):
                if i == 1:
                    headers = row  # 第一行作为表头
                else:
                    current_chunk.append(row)
                    
                    # 达到分块大小时处理当前块
                    if len(current_chunk) >= chunk_size:
                        df = pd.DataFrame(current_chunk, columns=headers)
                        data_chunks.append(df)
                        current_chunk = []
                        
                        # 定期垃圾回收，防止内存占用过高
                        if i % 10000 == 0:
                            gc.collect()
            
            # 处理最后一块数据
            if current_chunk and headers:
                df = pd.DataFrame(current_chunk, columns=headers)
                data_chunks.append(df)
            
            wb.close()  # 关闭工作簿释放资源
            
            result_msg = f"流式读取完成，共{i}行，分{len(data_chunks)}块处理"
            logging.info(result_msg)
            return "success", data_chunks, result_msg
            
        except Exception as e:
            error_msg = f"流式读取Excel失败：{str(e)}"
            logging.error(error_msg)
            return "error", [], error_msg
    # ======================== 流式读取方法结束 ========================
    
    # ======================== 新增：向量化计算方法 ========================
    @performance_counter
    def vectorized_calculation(self, df: pd.DataFrame, 
                              operations: Dict[str, Union[Callable, str]]) -> pd.DataFrame:
        """
        使用pandas向量化操作进行批量计算，替代循环遍历单元格
        向量化操作比循环快10-100倍，特别适合大数据集
        :param df: 输入DataFrame
        :param operations: 操作字典，键为新列名，值为计算函数或表达式
        :return: 包含新列的DataFrame
        """
        if not perf_config.vectorization_enabled:
            return df
        
        result_df = df.copy()
        
        for new_col, calc_func in operations.items():
            try:
                if callable(calc_func):
                    # 使用向量化函数计算
                    result_df[new_col] = calc_func(result_df)
                elif isinstance(calc_func, str):
                    # 使用pandas的eval表达式计算（更快）
                    try:
                        result_df[new_col] = result_df.eval(calc_func)
                    except:
                        # eval失败时回退到普通计算
                        result_df[new_col] = pd.eval(calc_func, target=result_df)
            except Exception as e:
                logging.warning(f"向量化计算列 '{new_col}' 失败: {e}")
                continue
        
        return result_df
    # ======================== 向量化计算方法结束 ========================
    
    # ======================== 新增：内存批量操作方法 ========================
    @performance_counter
    def modify_cells_in_memory(self, file_path: str, 
                              modifications: List[Dict],
                              save_interval: int = 1000) -> Tuple[str, str, str]:
        """
        在内存中批量修改Excel单元格，最后一次性保存
        避免频繁磁盘读写，显著提升批量修改性能
        :param file_path: 输入Excel路径
        :param modifications: 修改列表，每个元素为{
            'cell': 'A1' 或 ('A', 1),  # 单元格位置
            'value': '新值',           # 新值
            'style': {...}             # 样式字典（可选）
        }
        :param save_interval: 保存间隔，每处理指定数量单元格后保存检查点
        :return: (状态, 新文件路径, 提示信息)
        """
        try:
            valid, error_msg = validate_file_path(file_path, self.supported_ext)
            if not valid:
                return "error", "", error_msg
            
            output_path = get_output_path(file_path, "_modified")
            
            # 加载工作簿到内存
            wb = load_workbook(file_path)
            ws = wb.active
            
            # 在内存中批量修改，避免多次保存
            for i, mod in enumerate(modifications, 1):
                # 解析单元格位置
                if isinstance(mod['cell'], tuple):
                    col, row = mod['cell']
                    cell = ws[f"{col}{row}"]
                else:
                    cell = ws[mod['cell']]
                
                # 设置值
                cell.value = mod.get('value')
                
                # 设置样式（如果有）
                if 'style' in mod:
                    style = mod['style']
                    if 'font' in style:
                        font_style = style['font']
                        cell.font = Font(**font_style)
                    if 'fill' in style:
                        fill_style = style['fill']
                        cell.fill = PatternFill(**fill_style)
                
                # 定期保存检查点，防止数据丢失
                if i % save_interval == 0:
                    temp_path = get_output_path(file_path, f"_checkpoint_{i}")
                    wb.save(temp_path)
                    if perf_config.detailed_logging:
                        logging.debug(f"检查点保存：{temp_path}")
            
            # 最终保存
            wb.save(output_path)
            wb.close()
            
            result_msg = f"内存批量修改完成，处理{len(modifications)}个单元格"
            logging.info(result_msg)
            return "success", output_path, result_msg
            
        except Exception as e:
            error_msg = f"内存批量修改失败：{str(e)}"
            logging.error(error_msg)
            return "error", "", error_msg
    # ======================== 内存批量操作方法结束 ========================
    
    # ======================== 新增：批量处理方法 ========================
    @performance_counter
    def batch_process_files(self, file_paths: List[str], 
                           process_func: Callable,
                           use_multiprocessing: bool = False,
                           batch_size: int = 5) -> Tuple[str, List[Any], str]:
        """
        批量处理多个Excel文件，支持多线程/多进程
        充分利用系统资源，提升处理效率
        :param file_paths: 文件路径列表
        :param process_func: 处理函数，接收文件路径返回处理结果
        :param use_multiprocessing: 是否使用多进程（CPU密集型任务）
        :param batch_size: 批处理大小，控制并发数
        :return: (状态, 处理结果列表, 提示信息)
        """
        try:
            from .common_utils import BatchProcessor
            
            processor = BatchProcessor(use_multiprocessing=use_multiprocessing)
            results = processor.process_files(file_paths, process_func, batch_size)
            
            # 统计成功数量
            success_count = sum(1 for r in results if r is not None)
            result_msg = f"批量处理完成，成功{success_count}/{len(file_paths)}个文件"
            
            return "success", results, result_msg
            
        except Exception as e:
            error_msg = f"批量处理失败：{str(e)}"
            logging.error(error_msg)
            return "error", [], error_msg
    # ======================== 批量处理方法结束 ========================
    
    # ======================== 新增：xlwings处理方法（可选） ========================
    @performance_counter
    def process_with_xlwings(self, file_path: str, 
                            process_func: Callable,
                            visible: bool = False) -> Tuple[str, Any, str]:
        """
        使用xlwings调用Excel客户端处理超大文件（需要安装Excel）
        牺牲跨平台性换取处理超大文件的效率和功能
        :param file_path: Excel文件路径
        :param process_func: 处理函数，接收xlwings的Book对象
        :param visible: 是否显示Excel界面
        :return: (状态, 处理结果, 提示信息)
        """
        try:
            import xlwings as xw
            
            # 启动Excel应用
            app = xw.App(visible=visible, add_book=False)
            
            try:
                # 打开工作簿
                wb = app.books.open(file_path)
                
                # 执行处理函数
                result = process_func(wb)
                
                # 保存并关闭
                output_path = get_output_path(file_path, "_xlwings_processed")
                wb.save(output_path)
                wb.close()
                
                app.quit()
                
                return "success", output_path, f"xlwings处理完成：{output_path}"
                
            except Exception as e:
                app.quit()
                raise e
                
        except ImportError:
            return "error", None, "xlwings未安装，无法使用此功能"
        except Exception as e:
            error_msg = f"xlwings处理失败：{str(e)}"
            logging.error(error_msg)
            return "error", None, error_msg
    # ======================== xlwings处理方法结束 ========================
    
    # ======================== 新增：性能模式配置方法 ========================
    def enable_performance_mode(self, enable: bool = True):
        """启用/禁用性能模式，控制性能优化开关"""
        from .common_utils import perf_config
        if enable:
            perf_config.enable_performance_mode()
            logging.info("Excel引擎性能模式已启用")
        else:
            perf_config.disable_performance_mode()
            logging.info("Excel引擎性能模式已禁用")
    # ======================== 性能模式配置方法结束 ========================
    