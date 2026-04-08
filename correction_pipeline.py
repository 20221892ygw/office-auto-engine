"""
代码修正管道模块（纯函数，可独立测试）

从 instruction_parser.py 的 _safe_execute_code 中提取出来。
接收模型生成的原始代码，经过多阶段修正后返回可执行代码。

修正规则索引：
  修正0    - Windows 路径反斜杠 → 正斜杠
  修正0b   - 移除模型自定义的引擎类定义（class ExcelEngine/WordEngine/PPTEngine）
  修正1    - 移除错误的 import 语句（白名单机制）
  修正1.5  - 输出路径补全（目录路径自动添加文件名）
  修正3    - 引擎实例化变量名标准化
  修正4    - engine.get_output_path() → get_output_path()
  修正5    - 不存在的函数调用名映射
  修正6    - 自动补全缺失的标准库导入
  修正6.4  - 文件扩展名被篡改检测与还原
  修正7    - 跨引擎协作 + 自动补全引擎实例化
  修正8a   - 错误方法名映射（read_worksheet→read_excel 等）
  修正8b   - 中文状态值修正（'成功'→"success"）
  修正8c   - 单变量赋值 → 三元组解包
  修正8d   - 二元组解包 → 三元组解包
  修正8e   - 三元组解包顺序修正
  修正8f   - pd.read_excel → engine.read_excel
  修正8g   - df.to_excel → engine.save_df_to_excel
  修正8h   - engine.status/error/message 伪属性修正
  修正8h-extra - engine.get_status() 等伪方法修正
  修正8i   - filter_data 错误调用 → filter_by_value
  修正8j   - filter_by_value 非法关键字参数修正
  修正8l   - 移除错误的 Document 对象访问（doc.paragraphs/doc.content）
  修正8l-extra - 危险的split索引访问修复（必须在8l之后）
  修正10   - try-except 移除 + 状态检查插入
  修正14   - 循环变量作用域保护
  修正15a  - 移除编造的 pd.ExcelWriter 上下文块
  修正15b  - 移除 matplotlib 代码块
  修正15c  - 移除编造的引擎方法调用
  修正15d  - 空代码块检测与 pass 插入
  修正15e  - 图表代码智能重建
  修正16   - 自动补充写回操作（无写回时默认保存到原文件新sheet）
  修正8m   - Word表格数据提取逻辑修复（capture标志位模式）
"""

import re

# 使用独立 logger（避免依赖 instruction_parser 的 logging 配置）
import logging
logger = logging.getLogger(__name__)


def apply_all_corrections(code: str, original_instruction: str = "") -> str:
    """
    对模型生成的代码进行多阶段自动修正。
    
    纯函数设计：无状态、无副作用（除日志），可被独立导入和测试。
    
    :param code: 模型生成的原始 Python 代码
    :param original_instruction: 用户的原始自然语言指令（用于意图检测，如文件扩展名、图表意图）
    :return: 修正后的可执行代码
    """
    code_to_exec = code

    # ======================== 代码自动修正 ========================

    # 修正-1：路径修复（从原始指令中提取正确路径，替换生成代码中的错误路径）
    if original_instruction:
        # 从原始指令中提取文件路径
        path_patterns = [
            r'([A-Z]:[/\\][^\s\n]+\.(xlsx|xls|docx|doc|pptx|ppt))',
            r'([^\s\n]+\.(xlsx|xls|docx|doc|pptx|ppt))(?=[\s\n]|$)'
        ]
        correct_path = None
        for pattern in path_patterns:
            match = re.search(pattern, original_instruction, re.IGNORECASE)
            if match:
                correct_path = match.group(1)
                break

        if correct_path:
            # 规范化路径（统一使用正斜杠）
            correct_path_normalized = correct_path.replace('\\', '/')
            logger.info(f"修正-1: 从指令中提取到正确路径: {correct_path_normalized}")

            # 在生成的代码中查找所有路径赋值语句
            # 匹配: path = "..." 或 file_path = "..." 或 excel_path = "..."
            path_var_pattern = r'(\w*path\w*)\s*=\s*[r]?["\']([^"\']+)["\']'
            matches = list(re.finditer(path_var_pattern, code_to_exec, re.IGNORECASE))

            # 输出路径变量名关键词（包含这些关键词的变量不应该被替换为源数据路径）
            # 使用子串匹配，支持 output_file_path、output_path、result_file_path 等变体
            output_var_keywords = ['output', 'result', 'save', 'out']

            for match in matches:
                var_name = match.group(1).lower()  # 转小写以匹配
                old_path = match.group(2)
                
                # 跳过输出路径变量（避免把输出路径错误替换为源数据路径）
                # 使用子串匹配：任何包含 output/result/save/out 的变量名都视为输出路径
                is_output_var = any(keyword in var_name for keyword in output_var_keywords)
                if is_output_var:
                    logger.info(f"修正-1: 跳过输出路径变量 {match.group(1)} = {old_path}")
                    continue
                
                # 检查是否是文件路径（包含文件扩展名）
                if re.search(r'\.(xlsx|xls|docx|doc|pptx|ppt)$', old_path, re.IGNORECASE):
                    # 检查扩展名是否与正确路径一致（不跨类型替换，如 .pptx → .xlsx）
                    old_ext = re.search(r'\.(\w+)$', old_path, re.IGNORECASE)
                    correct_ext = re.search(r'\.(\w+)$', correct_path_normalized, re.IGNORECASE)
                    if old_ext and correct_ext and old_ext.group(1).lower() != correct_ext.group(1).lower():
                        # 扩展名不同，跳过（避免把 output_path.pptx 替换成 .xlsx）
                        continue
                    # 替换为正确的路径
                    old_statement = match.group(0)
                    new_statement = f'{var_name} = "{correct_path_normalized}"'
                    code_to_exec = code_to_exec.replace(old_statement, new_statement)
                    logger.info(f"修正-1: 路径修复 {old_path} → {correct_path_normalized}")

    # 修正-1.5：输出路径补全（用户只给目录时，根据任务内容生成文件名）
    # 场景：用户说"保存到C:/Users/xxx/Desktop/"，模型直接用这个路径会报错
    # 修正：检测output_path是否为目录（以/或\\结尾），如果是则根据任务关键词补充文件名
    if original_instruction:
        output_path_pattern = r'(output_path|output_file|result_path|save_path)\s*=\s*[r]?["\']([^"\']+)["\']'
        for match in re.finditer(output_path_pattern, code_to_exec, re.IGNORECASE):
            var_name = match.group(1)
            path_value = match.group(2)
            # 检查是否为目录路径（以/或\\结尾，且没有文件扩展名）
            if (path_value.endswith('/') or path_value.endswith('\\')) and not re.search(r'\.\w+$', path_value):
                # 根据任务关键词生成文件名
                task_keywords = {
                    '待办': '待办事项.xlsx',
                    '筛选': '筛选结果.xlsx',
                    '过滤': '筛选结果.xlsx',
                    '统计': '统计结果.xlsx',
                    '分析': '分析结果.xlsx',
                    '汇总': '汇总结果.xlsx',
                    '图表': '图表数据.xlsx',
                    '提取': '提取结果.xlsx',
                }
                filename = 'result.xlsx'  # 默认文件名
                for keyword, suggested_name in task_keywords.items():
                    if keyword in original_instruction:
                        filename = suggested_name
                        break
                # 补全路径
                new_path = path_value.rstrip('/\\') + '/' + filename
                old_statement = match.group(0)
                new_statement = f'{var_name} = "{new_path}"'
                code_to_exec = code_to_exec.replace(old_statement, new_statement)
                logger.info(f"修正-1.5: 输出路径补全 {path_value} → {new_path}")

    # 修正1：移除所有错误的 import 语句（类和函数已预置在执行环境中）
    IMPORT_WHITELIST = [
        'os', 'sys', 'json', 're', 'pathlib', 'math', 'datetime',
        'collections', 'itertools', 'typing', 'pandas',
        'pptx', 'openpyxl', 'docx',  # Office文档库
    ]
    # 修正1的正则：保留白名单库的 from import（包括 from pptx.xxx import 等子模块）
    code_to_exec = re.sub(
        r'^from\s+(?!(' + '|'.join(IMPORT_WHITELIST) + r')[\s.])\S+.*$',
        '', code_to_exec, flags=re.MULTILINE
    )
    code_to_exec = re.sub(
        r'^import\s+(?:(' + '|'.join(IMPORT_WHITELIST) + r'))\s+as\s+\w+.*$',
        lambda m: m.group(0),  # 保留白名单库的 import ... as ... 语句
        code_to_exec, flags=re.MULTILINE
    )
    code_to_exec = re.sub(r'^import\s+(?!(' + '|'.join(IMPORT_WHITELIST) + r')\b)\S+\s+as\s+\w+.*$', '', code_to_exec, flags=re.MULTILINE)

    # 修正3：修复引擎实例化方式
    all_engine_defs = re.findall(r'\b(\w+_engine)\s*=\s*(ExcelEngine|WordEngine|PPTEngine)\s*\(\)', code_to_exec)
    if len(all_engine_defs) <= 1:
        for var_name, engine_class in all_engine_defs:
            code_to_exec = re.sub(
                rf'{var_name}\s*=\s*{engine_class}\s*\(\)',
                f'engine = {engine_class}()',
                code_to_exec
            )
            code_to_exec = re.sub(
                rf'\b{var_name}\.',
                'engine.',
                code_to_exec
            )

    # 修正4：修复 "engine.get_output_path(...)" 为 "get_output_path(...)"
    code_to_exec = re.sub(
        r'(\w+)\.get_output_path\s*\(',
        r'get_output_path(',
        code_to_exec
    )

    # 修正5：修复不存在的函数调用名
    code_to_exec = re.sub(r'\.write_to_excel\s*\(', r'.save_df_to_excel(', code_to_exec)
    code_to_exec = re.sub(r'\.write_row\s*\(', r'.save_df_to_excel(', code_to_exec)
    code_to_exec = re.sub(r'\.save_excel\s*\(', r'.save_df_to_excel(', code_to_exec)
    code_to_exec = re.sub(r'\.export_to_excel\s*\(', r'.save_df_to_excel(', code_to_exec)

    # 修正6：自动添加缺失的关键标准库导入
    if 'import os' not in code_to_exec and ('os.' in code_to_exec or 'listdir' in code_to_exec or 'getcwd()' in code_to_exec or 'expanduser' in code_to_exec or 'path.join' in code_to_exec):
        code_to_exec = 'import os\n' + code_to_exec
    if 'import pandas as pd' not in code_to_exec and ('DataFrame' in code_to_exec or 'pd.' in code_to_exec):
        code_to_exec = 'import pandas as pd\n' + code_to_exec

    # 修正0：自动修复 Windows 路径字符串转义问题
    if '\\' in code_to_exec and re.search(r'[A-Za-z]:[\\]', code_to_exec):
        lines = code_to_exec.split('\n')
        fixed_lines = []
        for line in lines:
            if re.search(r'[A-Za-z]:[\\]', line):
                fixed_line = line.replace('\\', '/')
                fixed_line = re.sub(r'\br(["\'])', r'\1', fixed_line)
                fixed_lines.append(fixed_line)
            else:
                fixed_lines.append(line)
        code_to_exec = '\n'.join(fixed_lines)

    # 修正0b：移除模型自定义的引擎类定义
    def remove_custom_class_defs(code):
        engine_classes = ['ExcelEngine', 'WordEngine', 'PPTEngine']
        lines = code.split('\n')
        new_lines = []
        i = 0
        removed_classes = set()
        while i < len(lines):
            line = lines[i]
            class_match = re.match(r'^(\s*)class\s+(ExcelEngine|WordEngine|PPTEngine)\s*[:\(:]', line)
            if class_match:
                cls_name = class_match.group(2)
                removed_classes.add(cls_name)
                class_indent = len(class_match.group(1))
                i += 1
                while i < len(lines):
                    cl = lines[i]
                    if not cl.strip():
                        i += 1
                        continue
                    cl_indent = len(cl) - len(cl.lstrip())
                    if cl_indent <= class_indent:
                        break
                    i += 1
                continue
            new_lines.append(line)
            i += 1
        
        code = '\n'.join(new_lines)
        
        if removed_classes:
            for cls in removed_classes:
                if not re.search(rf'\b\w+\s*=\s*{cls}\s*\(\)', code):
                    lines2 = code.split('\n')
                    insert_pos = 0
                    for j, l in enumerate(lines2):
                        if l.strip() and not l.strip().startswith('#') and not l.strip().startswith('import'):
                            insert_pos = j
                            break
                    lines2.insert(insert_pos, f'engine = {cls}()')
                    code = '\n'.join(lines2)
            logger.info(f"修正0b: 移除模型自定义的类定义 {removed_classes}")
        
        return code
    
    code_to_exec = remove_custom_class_defs(code_to_exec)

    # 修正6.4：检测文件扩展名被篡改
    EXT_MAP = {'.docx': 'WordEngine', '.doc': 'WordEngine', '.pptx': 'PPTEngine', '.ppt': 'PPTEngine',
               '.xlsx': 'ExcelEngine', '.xls': 'ExcelEngine'}
    orig_ext_match = re.search(r'\.(docx|doc|pptx|ppt|xlsx|xls)\b', original_instruction, re.IGNORECASE)
    orig_ext = f'.{orig_ext_match.group(1).lower()}' if orig_ext_match else None

    if orig_ext and orig_ext in EXT_MAP:
        target_engine = EXT_MAP[orig_ext]
        read_funcs = ['read_word', 'read_ppt']
        for rf in read_funcs:
            code_to_exec = re.sub(
                rf'({rf}\s*\([^)]*?)\.xlsx\b(?=["\'\)])',
                rf'\1{orig_ext}',
                code_to_exec
            )
        if target_engine != 'ExcelEngine':
            if 'ExcelEngine()' in code_to_exec and f'{target_engine}()' not in code_to_exec:
                code_to_exec = code_to_exec.replace('ExcelEngine()', f'{target_engine}()')
        elif target_engine == 'ExcelEngine':
            for wrong_engine in ['WordEngine', 'PPTEngine']:
                if f'{wrong_engine}()' in code_to_exec and 'ExcelEngine()' not in code_to_exec:
                    other_engines = [e for e in ['ExcelEngine', 'WordEngine', 'PPTEngine'] if e != wrong_engine]
                    if not any(f'{e}()' in code_to_exec for e in other_engines):
                        code_to_exec = code_to_exec.replace(f'{wrong_engine}()', 'ExcelEngine()')

    # 修正7：通用跨引擎协作 + 自动补全引擎实例化
    # 注意：同时检测 pd.read_excel / pd.read_word 等，因为修正8f会将其替换为 engine.xxx()
    #       修正7在8f之前运行，所以需要"预判"8f之后会需要哪些引擎
    ENGINE_METHODS_MAP = {
        'ExcelEngine': ['read_excel', 'calc_column_stats', 'groupby_stats', 'filter_data',
                      'filter_by_value', 'find_column_by_value', 'generate_chart',
                      'modify_cell_format', 'save_df_to_excel'],
        'WordEngine': ['read_word', 'edit_content', 'table_operations',
                      'batch_modify_format', 'set_header_footer', 'generate_toc',
                      'remove_first_page_header_footer', 'set_page_margins',
                      'set_header_with_border', 'set_section_page_numbers',
                      'set_headers_by_section', 'insert_image'],
        'PPTEngine': ['read_ppt', 'add_slide', 'modify_text_style', 'insert_image', 'save_df_to_ppt'],
    }

    # pd API → 对应引擎的映射（修正8f/8g 会将 pd.xxx 转为 engine.xxx）
    PD_TO_ENGINE_METHODS = {
        'read_excel': 'ExcelEngine',
        'read_word': 'WordEngine',
        'read_ppt': 'PPTEngine',
    }

    engines_needed = set()
    engine_to_vars = {}
    # 检测 engine.xxx() 和 xxx_engine.xxx() 调用
    for engine_class, methods in ENGINE_METHODS_MAP.items():
        for method in methods:
            m1 = re.search(rf'\bengine\.{method}\s*\(', code_to_exec)
            if m1:
                engines_needed.add(engine_class)
                engine_to_vars.setdefault(engine_class, set()).add('engine')
            m2 = re.search(rf'\b(\w+_engine)\.{method}\s*\(', code_to_exec)
            if m2:
                engines_needed.add(engine_class)
                engine_to_vars.setdefault(engine_class, set()).add(m2.group(1))

    # 预判修正8f/8g会产生的引擎调用：检测 pd.read_excel 等
    for pd_method, engine_class in PD_TO_ENGINE_METHODS.items():
        if re.search(rf'\bpd\.{pd_method}\s*\(', code_to_exec):
            engines_needed.add(engine_class)
            engine_to_vars.setdefault(engine_class, set()).add('engine')

    defined_instances = {}
    for var, cls in re.findall(r'\b(\w+)\s*=\s*(ExcelEngine|WordEngine|PPTEngine)\s*\(\)', code_to_exec):
        defined_instances[var] = cls
    defined_engines = set(defined_instances.values())
    missing_engines = engines_needed - defined_engines

    if missing_engines:
        lines = code_to_exec.split('\n')
        insert_pos = 0
        for i, line in enumerate(lines):
            stripped = line.strip()
            if stripped and not stripped.startswith('import ') and not stripped.startswith('from '):
                insert_pos = i
                break
        engine_var_map_local = {
            'ExcelEngine': 'excel_engine',
            'WordEngine': 'word_engine',
            'PPTEngine': 'ppt_engine',
        }
        for engine_class in missing_engines:
            if len(engines_needed) == 1:
                var_name = 'engine'
            else:
                var_name = engine_var_map_local[engine_class]
            lines.insert(insert_pos, f'{var_name} = {engine_class}()')
            insert_pos += 1
        code_to_exec = '\n'.join(lines)

    if len(engines_needed) > 1:
        engine_var_map = {
            'ExcelEngine': 'excel_engine',
            'WordEngine': 'word_engine',
            'PPTEngine': 'ppt_engine',
        }
        for engine_class, methods in ENGINE_METHODS_MAP.items():
            if engine_class in engines_needed:
                target_var = engine_var_map[engine_class]
                for method in methods:
                    code_to_exec = re.sub(
                        rf'\bengine\.{method}\s*\(',
                        f'{target_var}.{method}(',
                        code_to_exec
                    )

        method_to_engine_var = {}
        for engine_class, methods in ENGINE_METHODS_MAP.items():
            for method in methods:
                method_to_engine_var[method] = engine_var_map[engine_class]
        for engine_class, methods in ENGINE_METHODS_MAP.items():
            wrong_vars = [v for cls, v in engine_var_map.items() if cls != engine_class]
            for wrong_var in wrong_vars:
                for method in ENGINE_METHODS_MAP[engine_class]:
                    correct_var = engine_var_map[engine_class]
                    code_to_exec = re.sub(
                        rf'\b{re.escape(wrong_var)}\.{method}\s*\(',
                        f'{correct_var}.{method}(',
                        code_to_exec
                    )

        code_to_exec = re.sub(
            r'\bengine\s*=\s*(ExcelEngine|WordEngine|PPTEngine)\s*\(\)',
            lambda m: f'{engine_var_map[m.group(1)]} = {m.group(1)}()',
            code_to_exec
        )

        current_defined = set()
        for var, cls in re.findall(r'\b(\w+)\s*=\s*(ExcelEngine|WordEngine|PPTEngine)\s*\(\)', code_to_exec):
            current_defined.add(cls)
        still_missing = engines_needed - current_defined
        if still_missing:
            lines = code_to_exec.split('\n')
            insert_pos = 0
            for i, line in enumerate(lines):
                stripped = line.strip()
                if stripped and not stripped.startswith('import ') and not stripped.startswith('from '):
                    insert_pos = i
                    break
            for engine_class in still_missing:
                var_name = engine_var_map[engine_class]
                lines.insert(insert_pos, f'{var_name} = {engine_class}()')
                insert_pos += 1
            code_to_exec = '\n'.join(lines)

    # 通用引擎方法列表
    ENGINE_METHODS = [
        'read_excel', 'read_word', 'read_ppt',
        'calc_column_stats', 'groupby_stats',
        'filter_data', 'filter_by_value', 'find_column_by_value',
        'generate_chart', 'modify_cell_format', 'save_df_to_excel',
        'edit_content', 'table_operations',
        'add_slide', 'modify_text_style', 'insert_image', 'save_df_to_ppt',
    ]
    METHODS_REGEX = '|'.join(ENGINE_METHODS)

    # 修正8a: 错误方法名映射
    method_mapping = {
        'read_worksheet': 'read_excel', 'load_sheet': 'read_excel',
        'get_sheet': 'read_excel', 'load_excel': 'read_excel',
        'open_excel': 'read_excel', 'get_data': 'read_excel',
        'read_data': 'read_excel', 'load_workbook': 'read_excel',
        'get_workbook': 'read_excel', 'get_table': 'read_excel',
        'read_sheet': 'read_excel',
        'save_to_excel': 'save_df_to_excel', 'store_to_excel': 'save_df_to_excel',
        'output_to_excel': 'save_df_to_excel', 'export_excel': 'save_df_to_excel',
    }
    for wrong, correct in method_mapping.items():
        code_to_exec = re.sub(rf'\.{wrong}\s*\(', f'.{correct}(', code_to_exec)

    # 修正8b: 中文状态值
    code_to_exec = code_to_exec.replace("'成功'", '"success"')
    code_to_exec = code_to_exec.replace('"成功"', '"success"')
    code_to_exec = code_to_exec.replace("'失败'", '"error"')
    code_to_exec = code_to_exec.replace('"失败"', '"error"')

    # 修正8c: 单变量赋值 → 三元组解包
    single_var_pat = re.compile(
        rf'^(\s*)(\w+)\s*=\s*(\w+)\.({METHODS_REGEX})\s*\(', re.MULTILINE
    )
    def fix_single_var(m):
        indent, var_name, eng, method = m.group(1), m.group(2), m.group(3), m.group(4)
        # 如果变量名已经是 status/msg，不要重复，使用 result 作为数据变量名
        if var_name.lower() == 'status':
            return f'{indent}status, result, msg = {eng}.{method}('
        elif var_name.lower() == 'msg' or var_name.lower() == 'message':
            return f'{indent}status, result, msg = {eng}.{method}('
        else:
            return f'{indent}status, {var_name}, msg = {eng}.{method}('
    code_to_exec = single_var_pat.sub(fix_single_var, code_to_exec)

    # 修正8d: 二元组解包 → 三元组解包
    two_var_pat = re.compile(
        rf'^(\s*)(\w+)\s*,\s*(\w+|_)\s*=\s*(\w+)\.({METHODS_REGEX})\s*\(', re.MULTILINE
    )
    code_to_exec = two_var_pat.sub(
        lambda m: f'{m.group(1)}status, {m.group(2)}, msg = {m.group(4)}.{m.group(5)}(',
        code_to_exec
    )

    # 修正8e: 三元组解包顺序修正
    data_var_names = ['df', 'data', 'dataframe', 'content', 'result', 'output', 'table', 'sheet', 'workbook']
    status_var_names = ['status', 'state', 'result_status', 'op_status']
    three_var_pat = re.compile(
        rf'^(\s*)(\w+)\s*,\s*(\w+)\s*,\s*(\w+)\s*=\s*(\w+)\.({METHODS_REGEX})\s*\(', re.MULTILINE
    )

    def fix_three_var(code):
        matches = list(three_var_pat.finditer(code))
        if not matches:
            return code
        for match in reversed(matches):
            indent, var1, var2, var3, eng, method = match.groups()
            v1l = var1.lower()
            is_data = any(v1l.startswith(d) or v1l.endswith(d) or v1l == d for d in data_var_names)
            is_status = any(v1l.startswith(s) or v1l.endswith(s) or v1l == s for s in status_var_names)
            new_line = None
            if is_data and not is_status:
                new_line = f'{indent}{var2}, {var1}, {var3} = {eng}.{method}('
            elif is_status and var2.lower() in data_var_names:
                continue
            if new_line:
                code = code[:match.start()] + new_line + code[match.end():]
        return code

    code_to_exec = fix_three_var(code_to_exec)

    # 修正8f: pd.read_excel → engine.read_excel
    # 触发条件：代码中包含 pd.read_excel（无论是否有 ExcelEngine 实例）
    # 场景：模型可能直接使用 pd.read_excel 而不创建引擎实例
    if 'pd.read_excel' in code_to_exec:
        # 【新增】检测 sheet_name=None 参数（读取所有工作表，返回字典）
        # 问题：pd.read_excel(sheet_name=None) 返回 {sheet名: DataFrame}
        #       但 engine.read_excel() 只返回单个 DataFrame
        #       如果模型后续用 df['SheetName'] 访问，会出错
        # 解决：移除 sheet_name=None 参数，使用默认读取第一个sheet
        #       并修复后续的 df['SheetName'] 访问模式
        
        # 在代码被其他修正改变之前，先检测和处理 sheet_name=None 问题
        # 检测模式：df = pd.read_excel(..., sheet_name=None, ...)
        #           或 status, df, msg = pd.read_excel(..., sheet_name=None, ...)
        sheet_none_pattern = re.compile(
            r'(\w+)\s*=\s*pd\.read_excel\s*\([^)]*sheet_name\s*=\s*None[^)]*\)',
            re.MULTILINE
        )
        sheet_none_match = sheet_none_pattern.search(code_to_exec)
        
        if sheet_none_match:
            # 提取df变量名（可能是 df 或 status, df, msg 形式）
            assignment = sheet_none_match.group(0)
            if ',' in assignment:
                # status, df, msg = pd.read_excel(...) 形式
                df_var_match = re.search(r',\s*(\w+)\s*,', assignment)
                if df_var_match:
                    df_var_name = df_var_match.group(1)
                else:
                    df_var_name = 'df'  # 默认
            else:
                # df = pd.read_excel(...) 形式
                df_var_name = sheet_none_match.group(1)
            
            logger.info(f"修正8f: 检测到 sheet_name=None (变量: {df_var_name})，将移除该参数并修复后续访问模式")
            
            # 移除 sheet_name=None 参数
            code_to_exec = re.sub(
                r'(pd\.read_excel\s*\([^)]*?),?\s*sheet_name\s*=\s*None([^)]*\))',
                r'\1\2',
                code_to_exec
            )
            # 清理可能残留的空参数（如 df = pd.read_excel(path, )）
            code_to_exec = re.sub(
                r'(pd\.read_excel\s*\([^)]*),\s*(\))',
                r'\1\2',
                code_to_exec
            )
            
            # 检测后续的 df['SheetName'] 访问模式并修复
            # 匹配：df['SheetName'][...] 或 df["SheetName"][...]
            # 修复为：df[...]
            def fix_sheet_access(match):
                indent = match.group(1)
                prefix = match.group(2)  # filtered_df = 
                df_var = match.group(3)
                sheet_name = match.group(4)
                rest = match.group(5)  # [df['列名'] == '值']
                
                # 移除第一层sheet索引
                fixed_line = f"{indent}{prefix}{df_var}{rest}"
                logger.info(f"修正8f: 移除错误的sheet索引访问 df['{sheet_name}']")
                return fixed_line
            
            sheet_access_pattern = re.compile(
                r'^(\s*)(\w+\s*=\s*)(' + df_var_name + r")\s*\[\s*['\"]([^'\"]+)['\"]\s*\](\[.*\])",
                re.MULTILINE
            )
            code_to_exec = sheet_access_pattern.sub(fix_sheet_access, code_to_exec)
        
        # 先替换 pd.read_excel 调用为 engine.read_excel
        code_to_exec = re.sub(r'\bpd\.read_excel\s*\(', 'engine.read_excel(', code_to_exec)
        # 再将单变量赋值改为三元组解包
        pd_read_pat = re.compile(r'^(\s*)(\w+)\s*=\s*engine\.read_excel\s*\(', re.MULTILINE)
        code_to_exec = pd_read_pat.sub(
            lambda m: f'{m.group(1)}status, {m.group(2)}, msg = engine.read_excel(',
            code_to_exec
        )
        logger.info("修正8f: pd.read_excel → engine.read_excel")

    # 修正8k: Word格式修改操作重定向到 engine.batch_modify_format()
    # 问题：模型用 from docx import Document + doc = Document(path) + 遍历段落修改 .font/.style
    #       修正8l会将其错误地转换为 read_word() 返回纯文本字符串，导致 'str' object has no attribute 'font'
    # 原因：格式修改需要直接操作Document对象，不能转为字符串处理
    # 检测策略（多条件组合）：
    #   1. 存在 doc = Document(path) 赋值
    #   2. 存在 for xxx in doc.paragraphs/tables 循环
    #   3. 循环体内有 .font/.style 等格式属性访问
    # 同时满足3个条件 → 判定为格式修改模式 → 整体替换为 batch_modify_format() 调用
    #
    # 【关键排除】若用户指令含"页码"相关关键词（罗马数字/arabic/编页码等），
    #             则跳过本规则，交由后续的 修正8k5 / 修正8k2-兜底 处理，
    #             避免"设置页码+字体"被误判为纯格式修改而丢失页码功能。
    has_doc_assign_8k = bool(re.search(r'\bdoc\s*=\s*Document\s*\(', code_to_exec))
    has_doc_paragraphs_loop_8k = bool(re.search(r'for\s+\w+\s+in\s+doc\.(?:paragraphs|tables)\b', code_to_exec))
    has_font_style_ops_8k = bool(re.search(r'(?:paragraph|para|run)\.(?:style\.font|font\.|line_spacing|paragraph_format)', code_to_exec))

    # 排除：用户指令含页码设置意图时跳过8k
    _page_number_skip_patterns = [
        r'页码', r'编[页号]码', r'[设加]页码', r'页脚.*(?:显示|居中)',
        r'罗马(?:数字)?', r'\b[Rr]oman\b(?!\s*[Nn]ew)', r'I\s*II\s*III',
        r'\barabic\b', r'1\s*2\s*3', r'page\s*(?:number|num)', r'PAGE',
        r'小五号.*页', r'页.*(?:I|II|III)',
    ]
    _is_page_number_intent_8k = False
    if original_instruction:
        for _pnp in _page_number_skip_patterns:
            try:
                if re.search(_pnp, original_instruction, re.IGNORECASE):
                    _is_page_number_intent_8k = True
                    break
            except re.error:
                pass

    if (has_doc_assign_8k and has_doc_paragraphs_loop_8k and has_font_style_ops_8k
            and not _is_page_number_intent_8k):
        # 提取文件路径（优先从 Document("literal") 中提取，其次从变量定义中提取）
        file_path = None
        # 情况1: doc = Document("literal_path")
        path_match = re.search(r'Document\s*\(\s*([r]?["\']([^"\']+)["\'])', code_to_exec)
        if path_match:
            file_path = path_match.group(2).replace('\\', '/')
        else:
            # 情况2: doc = Document(variable) → 从变量赋值中提取路径
            var_match = re.search(r'doc\s*=\s*Document\s*\((\w+)\)', code_to_exec)
            if var_match:
                var_name = var_match.group(1)
                var_def = re.search(re.escape(var_name) + r'\s*=\s*[r]?["\']([^"\']+)["\']', code_to_exec)
                if var_def:
                    file_path = var_def.group(1).replace('\\', '/')
                else:
                    # 情况3: 变量是函数参数 → 从函数调用实参中提取路径
                    # 例如: def func(file_path): doc = Document(file_path);  func(r'C:\path\xxx.docx')
                    param_match = re.search(
                        r'def\s+\w+\s*\([^)]*' + re.escape(var_name) + r'[^)]*\)\s*:',
                        code_to_exec
                    )
                    if param_match:
                        # 找到函数名
                        func_def_match = re.search(r'def\s+(\w+)\s*\(', code_to_exec)
                        if func_def_match:
                            func_name = func_def_match.group(1)
                            # 查找该函数的调用，提取第一个字符串实参
                            call_pattern = (
                                re.escape(func_name) +
                                r'\s*\(\s*([r]?(?:["\'])([^"\']+)(?:["\']))'
                            )
                            call_match = re.search(call_pattern, code_to_exec)
                            if call_match:
                                file_path = call_match.group(2).replace('\\', '/')

        # 提取格式参数的辅助函数
        def _extract_format_param(pattern, code, default=None):
            m = re.search(pattern, code, re.IGNORECASE)
            if not m:
                return default
            # 支持多组模式：返回第一个非None的捕获组
            for i in range(1, m.lastindex + 1):
                g = m.group(i)
                if g is not None:
                    return g
            return default

        font_name = _extract_format_param(
            r"(?:font|字体)\.name\s*=\s*['\"]([^'\"]+)['\"]", code_to_exec)
        if not font_name:
            # 回退：从用户原始指令中提取字体名（如"宋体"、"楷体"）
            _common_fonts = ['宋体', '黑体', '楷体', '仿宋', '微软雅黑', 'Times New Roman',
                            'Arial', 'Calibri', 'Georgia']
            for _cf in _common_fonts:
                if original_instruction and _cf.lower() in original_instruction.lower():
                    font_name = _cf
                    break
            if not font_name:
                font_name = "微软雅黑"
        # 提取字号（支持 Pt(数字) 和中文字号名称）
        font_size = _extract_format_param(
            r"Pt\s*\(\s*(\d+(?:\.\d+)?)\s*\)", code_to_exec, None)

        # 中文字号 → 磅值映射表（"小X" 必须排在 "X" 前面，避免"小四"被"四号"误匹配）
        cn_font_sizes = [
            ('初号', '42'), ('小初', '36'),
            ('一号', '26'), ('小一', '24'),
            ('二号', '22'), ('小二', '18'),
            ('三号', '16'), ('小三', '15'),
            ('小四', '12'), ('四号', '14'),
            ('五号', '10.5'), ('小五', '9'),
            ('六号', '7.5'), ('小六', '6.5'),
            ('七号', '5.5'), ('八号', '5'),
        ]
        # 从代码注释或文本中搜索中文字号（优先级高于 Pt(数字)）
        cn_size_found = None
        for cn_name, pt_val in cn_font_sizes:
            # 直接搜索中文字号名（不加\b，因为中文之间\b无效）
            if re.search(re.escape(cn_name), code_to_exec):
                cn_size_found = pt_val
                break
        if not cn_size_found and original_instruction:
            # 回退：从用户指令中搜索中文字号（用户可能说"小四"但LLM代码没写）
            for cn_name, pt_val in cn_font_sizes:
                if re.search(re.escape(cn_name), original_instruction):
                    cn_size_found = pt_val
                    break
        if cn_size_found:
            font_size = cn_size_found
        elif font_size is None:
            font_size = "12"  # 默认12磅

        line_spacing = None
        # 先从代码中搜索行间距
        _ls_search_scope = code_to_exec
        ls_match = re.search(
            r"(?:ONE_POINT_FIVE|1\.5|1,5)", _ls_search_scope)
        if ls_match:
            line_spacing = "1.5"
        else:
            line_spacing = _extract_format_param(
                r"(?:line_spacing|行距|间距)\s*=\s*(?:WD_LINE_SPACING\.)?(\S+?)(?:\s|$|\)|#)",
                _ls_search_scope)
        if not line_spacing and original_instruction:
            # 回退：从用户指令中搜索行间距
            # 匹配 "X.Y倍行距/间距/行" 或 "行距/间距 X.Y倍"
            _ls_inst_m = re.search(r'(\d+\.\d+)\s*倍(?:行|行距|间距)?|(?:行距|间距)\s*(\d+\.?\d*)\s*倍', original_instruction)
            if _ls_inst_m:
                line_spacing = _ls_inst_m.group(1) or _ls_inst_m.group(2)
            elif re.search(r'(?:^\s*1\s*倍|^单倍)', original_instruction):
                line_spacing = "1.0"
            elif re.search(r'(^2\s*倍|^两\s*倍|^双倍)', original_instruction):
                line_spacing = "2.0"
            elif re.search(r'(?:1\.5|一点五|一倍半)', original_instruction):
                line_spacing = "1.5"

        # 提取对齐方式
        alignment = None
        align_patterns = [
            r'(?:alignment|对齐)\s*=\s*(?:WD_PARAGRAPH_ALIGNMENT\.)(\w+)',
            r'(?:alignment|对齐)\s*=\s*[\'"](\S+?)[\'"]',
        ]
        for ap in align_patterns:
            am = re.search(ap, code_to_exec, re.IGNORECASE)
            if am:
                alignment = am.group(1)
                break

        # 提取段前段后间距（磅）
        space_before = None
        space_after = None
        # 段前: space_before = Pt(0) 或 段前.*0
        sb_m = re.search(r'(?:space_before|段前)\s*[:=]\s*(?:Pt\s*\(|)?(\d+(?:\.\d+)?)', code_to_exec, re.IGNORECASE)
        if sb_m:
            space_before = sb_m.group(1)
        sa_m = re.search(r'(?:space_after|段后)\s*[:=]\s*(?:Pt\s*\(|)?(\d+(?:\.\d+)?)', code_to_exec, re.IGNORECASE)
        if sa_m:
            space_after = sa_m.group(1)

        # 提取语义范围（摘要/正文/目录 → section索引）
        _scope_section = -1
        if original_instruction:
            if re.search(r'(?:摘要|abstract)', original_instruction, re.IGNORECASE):
                _scope_section = 0
            elif re.search(r'(?:(?:目录|toc)(?!.*生成)|第[一二]节)', original_instruction, re.IGNORECASE):
                # 目录部分通常在section 1（如果有分节的话）
                _scope_section = 1

        # 行距模式检测：是否为固定值（如"28磅"、"28pt"）
        if line_spacing and isinstance(line_spacing, str):
            pass  # 已是字符串格式，直接传递给engine
        elif line_spacing:
            # 检查用户指令中是否有固定值行距表述（如"28磅固定"）
            if original_instruction:
                _fixed_ls_m = re.search(r'(\d+\.?\d*)\s*磅\s*(?:固定|精确)', original_instruction)
                if _fixed_ls_m:
                    line_spacing = f'{_fixed_ls_m.group(1)}pt'

        # 构建替换代码
        has_word_engine = bool(re.search(r'\bword_engine\s*=\s*WordEngine\s*\(', code_to_exec))
        replace_start = re.search(r'^(\s*)doc\s*=\s*Document\s*\(', code_to_exec, re.MULTILINE)
        if not replace_start:
            logger.warning("修正8k: 无法定位 doc=Document 位置，跳过格式修改重定向")
        else:
            base_indent = replace_start.group(1)  # 原始 doc=... 的缩进（如 "    "）
            lines_before_doc = []
            if not has_word_engine:
                lines_before_doc.append(base_indent + "word_engine = WordEngine()")
            
            call_indent = base_indent  # 与原始 doc=... 同级缩进

        kw_args = [f'font_name="{font_name}"', f'font_size={font_size}']
        if line_spacing:
            kw_args.append(f'line_spacing={line_spacing}')
        if alignment:
            kw_args.append(f'alignment="{alignment}"')
        if space_before is not None:
            kw_args.append(f'space_before_pt={space_before}')
        if space_after is not None:
            kw_args.append(f'space_after_pt={space_after}')
        if _scope_section >= 0:
            kw_args.append(f'scope_by_section={_scope_section}')

        format_call = (
            f"{call_indent}status, result, msg = word_engine.batch_modify_format(\n"
            f"{call_indent}    \"{file_path or ''}\",\n"
            f"{call_indent}    {', '.join(kw_args)}\n"
            f"{call_indent})\n"
            f"{call_indent}if status == \"success\":\n"
            f"{call_indent}    print(f\"格式修改完成: {{result}}\")\n"
            f"{call_indent}else:\n"
            f"{call_indent}    print(f\"失败: {{msg}}\")"
        )

        # 替换整个 Document 操作块（从 doc = Document 到函数末尾或 save）
        if not file_path:
            logger.warning("修正8k: 无法提取文件路径，跳过格式修改重定向")
        else:
            base_indent_len = len(base_indent)  # 缩进长度（整数）
            # 找到 doc.save 或函数结束作为替换终点
            end_patterns = [
                r'doc\.save\s*\(',
                r'^(?:' + r'[ ]{' + str(max(base_indent_len,0)) + r'}\S|#.*$)',
            ]
            # 简单方案：从 doc=Document 开始到最后全部替换（因为整个函数都是格式修改）
            start_pos = replace_start.start()
            code_before = code_to_exec[:start_pos].rstrip('\n')
            # 检查是否有其他有意义的代码在doc.save之后（排除注释和空行）
            after_doc = code_to_exec[start_pos:]
            save_match = re.search(r'doc\.save\s*\([^)]+\)', after_doc)
            if save_match:
                # 只保留 doc.save 之前的缩进和后续调用代码
                after_save = after_doc[save_match.end():]
                # 过滤掉后续的无意义代码（仅保留顶层非Document操作的代码）
                remaining_lines = []
                for aline in after_save.split('\n'):
                    als = aline.strip()
                    if not als or als.startswith('#'):
                        remaining_lines.append(aline)
                        continue
                    # 保留函数调用（如 modify_xxx(file_path)）和变量赋值（如 path="xxx"）
                    if re.match(r'(?:\w+\s*\(|\w+\s*=)', als):
                        if 'Document' not in als and 'doc.' not in als:
                            remaining_lines.append(aline)
                            continue
                    break
                remaining_code = '\n'.join(remaining_lines)
            else:
                remaining_code = ""

            all_new_lines = lines_before_doc + [format_call]
            if remaining_code.strip():
                all_new_lines.append(remaining_code)

            code_to_exec = code_before + '\n' + '\n'.join(all_new_lines) + '\n'
            extra_info = f"font_name={font_name}, size={font_size}, spacing={line_spacing}"
            if alignment:
                extra_info += f", align={alignment}"
            if space_before is not None or space_after is not None:
                extra_info += f", space_bf={space_before}, space_af={space_after}"
            logger.info(f"修正8k: Word格式修改已重定向到 batch_modify_format({extra_info})")

    # 辅助函数：提取页眉/页脚文本（支持字面量、变量、add_run三种形式）
    def _extract_header_footer_text_8k2(code, var_names):
        """从代码中提取页眉/页脚文本内容
        支持多种形式：
        1) 字面量赋值: header.text = "智能办公" -> 返回 "智能办公"
        2) 变量赋值:   header.text = header_text   -> 从函数调用实参中提取
        3) add_run字面量: hp.add_run("某某大学") -> 返回 "某某大学"
        4) add_run变量:   run = hp.add_run(header_text) -> 从函数调用/赋值中提取
        """
        import re as _re

        # 策略1: .text = "字面量" 赋值匹配
        for vname in var_names:
            pattern = (
                r'(?:' + '|'.join(var_names) + r')'
                r'\.(?:text|\.text)\s*=\s*(?:"|\')(.*?)(?:"|\')'
            )
            m = _re.search(pattern, code, _re.IGNORECASE)
            if m:
                return m.group(1)

        # 策略2: add_run("字面量") 直接字符串
        # 匹配 hp.add_run("文本") 或 header.paragraphs[0].add_run('文本')
        addrun_literal_pat = (
            r'(?:' + '|'.join(var_names) + r')'
            r'\.add_run\s*\(\s*(?:"|\')(.*?)(?:"|\')\s*\)'
        )
        m2 = _re.search(addrun_literal_pat, code, _re.IGNORECASE)
        if m2:
            return m2.group(1)

        # 策略3: 变量匹配 - 找到 xxx.text = variable 的赋值
        for vname in var_names:
            var_assign_pattern = (
                r'(?:' + '|'.join(var_names) + r')'
                r'\.(?:text|\.text)\s*=\s*(\w+)'
            )
            var_m = _re.search(var_assign_pattern, code, _re.IGNORECASE)
            if not var_m:
                continue
            assigned_var = var_m.group(1)

            # 情况a: 变量是函数参数 -> 从函数调用实参中提取
            param_match = _re.search(
                r'def\s+\w+\s*\([^)]*' + _re.escape(assigned_var) + r'[^)]*\)\s*:',
                code
            )
            if param_match:
                func_def_m = _re.search(r'def\s+(\w+)\s*\(', code)
                if func_def_m:
                    fname = func_def_m.group(1)
                    call_pat = (
                        r'(?:^|\n)(?!\s*def\b)' +
                        _re.escape(fname) +
                        r'\s*\(([^)]*)\)'
                    )
                    call_m = _re.search(call_pat, code, _re.MULTILINE)
                    if call_m:
                        call_args_str = call_m.group(1)
                        args_list = _re.findall(r'[r]?(?:"([^"]*)"|\'([^\']*)\')', call_args_str)
                        flat_args = [a or b for a, b in args_list]
                        sig_m = _re.search(r'def\s+' + _re.escape(fname) + r'\s*\(([^)]*)\)', code)
                        if sig_m:
                            params_str = sig_m.group(1).strip()
                            param_names = [p.strip().split('=')[0].strip()
                                           for p in params_str.split(',') if p.strip()]
                            try:
                                idx = param_names.index(assigned_var)
                                if idx < len(flat_args):
                                    return flat_args[idx]
                            except (ValueError, IndexError):
                                pass

        # 策略4: add_run(变量名) - 从函数调用实参中提取
        for vname in var_names:
            addrun_var_pat = (
                r'(?:' + '|'.join(var_names) + r')'
                r'\.add_run\s*\(\s*(\w+)\s*\)'
            )
            am = _re.search(addrun_var_pat, code, _re.IGNORECASE)
            if not am:
                continue
            run_var = am.group(1)
            # 从函数参数中查找
            param_match = _re.search(
                r'def\s+\w+\s*\([^)]*' + _re.escape(run_var) + r'[^)]*\)\s*:',
                code
            )
            if param_match:
                func_def_m = _re.search(r'def\s+(\w+)\s*\(', code)
                if func_def_m:
                    fname = func_def_m.group(1)
                    call_pat = (
                        r'(?:^|\n)(?!\s*def\b)' +
                        _re.escape(fname) +
                        r'\s*\(([^)]*)\)'
                    )
                    call_m = _re.search(call_pat, code, _re.MULTILINE)
                    if call_m:
                        call_args_str = call_m.group(1)
                        args_list = _re.findall(r'[r]?(?:"([^"]*)"|\'([^\']*)\')', call_args_str)
                        flat_args = [a or b for a, b in args_list]
                        sig_m = _re.search(r'def\s+' + _re.escape(fname) + r'\s*\(([^)]*)\)', code)
                        if sig_m:
                            params_str = sig_m.group(1).strip()
                            param_names = [p.strip().split('=')[0].strip()
                                           for p in params_str.split(',') if p.strip()]
                            try:
                                idx = param_names.index(run_var)
                                if idx < len(flat_args):
                                    return flat_args[idx]
                            except (ValueError, IndexError):
                                pass

        # 策略5: 宽泛回退 - 搜索 .header 后任意链式调用上的 .add_run("字面量")
        # 处理 paragraph = header.paragraphs[0]; run = paragraph.add_run("文本") 这种模式
        broad_literal_pat = r'\.add_run\s*\(\s*(?:"|\')(.*?)(?:"|\')\s*\)'
        bm = _re.search(broad_literal_pat, code, _re.IGNORECASE)
        if bm:
            return bm.group(1)

        # 策略6: 宽泛回退 - .add_run(变量) 先查简单赋值，再查函数调用实参
        broad_var_pat = r'\.add_run\s*\(\s*(\w+)\s*\)'
        bvm = _re.search(broad_var_pat, code, _re.IGNORECASE)
        if bvm:
            bvar = bvm.group(1)

            # 策略6a: 直接查找变量赋值（如 header_text = "某某大学"）
            assign_m = _re.search(r'\b' + _re.escape(bvar) + r'\s*=\s*(?:"|\')(.*?)(?:"|\')', code)
            if assign_m:
                return assign_m.group(1)
            bparam_match = _re.search(
                r'def\s+\w+\s*\([^)]*' + _re.escape(bvar) + r'[^)]*\)\s*:',
                code
            )
            if bparam_match:
                bfunc_m = _re.search(r'def\s+(\w+)\s*\(', code)
                if bfunc_m:
                    bfname = bfunc_m.group(1)
                    bcall_pat = (
                        r'(?:^|\n)(?!\s*def\b)' +
                        _re.escape(bfname) +
                        r'\s*\(([^)]*)\)'
                    )
                    bcm = _re.search(bcall_pat, code, _re.MULTILINE)
                    if bcm:
                        bcall_args_str = bcm.group(1)
                        ba_list = _re.findall(r'[r]?(?:"([^"]*)"|\'([^\']*)\')', bcall_args_str)
                        bflat = [a or b for a, b in ba_list]
                        bsig_m = _re.search(r'def\s+' + _re.escape(bfname) + r'\s*\(([^)]*)\)', code)
                        if bsig_m:
                            bp_str = bsig_m.group(1).strip()
                            bparams = [p.strip().split('=')[0].strip()
                                       for p in bp_str.split(',') if p.strip()]
                            try:
                                bidx = bparams.index(bvar)
                                if bidx < len(bflat):
                                    return bflat[bidx]
                            except (ValueError, IndexError):
                                pass

        return ""

    # 辅助函数：从代码中提取字体名称（用于带横线页眉）
    def _extract_font_name_8k2(code):
        """从代码中提取 font.name 赋值的字体名称"""
        import re as _re
        # font.name = '宋体' 或 run.font.name = "宋体"
        m = _re.search(r'font\.name\s*=\s*[\'"]([\u4e00-\u9fa5\w]+)[\'"]', code)
        if m:
            return m.group(1)
        # 中文字体 eastAsia
        m2 = _re.search(r'eastAsia.*?[\'"]([\u4e00-\u9fa5\w]+)[\'"]', code)
        if m2:
            return m2.group(1)
        return "宋体"

    # 辅助函数：从代码或用户指令中提取字号
    def _extract_font_size_8k2(code):
        """从代码中提取 Pt(N) 中的 N"""
        import re as _re
        m = _re.search(r'font\.size\s*=\s*Pt\((\d+(?:\.\d+)?)\)', code)
        if m:
            return int(float(m.group(1)))
        return 9  # 默认小五号9磅

    # 修正8k2: Word页眉/页脚裸代码重定向到 engine 方法
    # 问题：模型生成 doc.sections[0].header / .footer 裸python-docx代码，
    #       没有使用 WordEngine 的页眉方法，导致：
    #       a) 无法利用引擎内置的 {page} 页码域代码生成能力
    #       b) 页脚的 {page} 变成纯文本而非动态页码
    #       c) 带横线页眉的横线无法正确设置（需要 set_header_with_border）
    # 路由策略：
    #   - 检测到"横线/下划线/bottom/underline"等关键词 -> set_header_with_border()
    #   - 否则 -> set_header_footer()（原有逻辑）
    # 检测条件：
    #   1. 存在 doc = Document(path)
    #   2. 存在 .sections 访问（如 doc.sections[0] 或 for s in doc.sections）
    #   3. 同时存在 .header 和 .footer 属性访问（或至少一个 + .paragraphs/.text 操作）
    # 排除：8k格式修改模式（.font/.style/.line_spacing），避免重复处理
    has_doc_8k2 = bool(re.search(r'\bdoc\s*=\s*Document\s*\(', code_to_exec))
    has_sections_8k2 = bool(re.search(r'\.sections\b', code_to_exec))
    has_header_access_8k2 = bool(re.search(r'\.header\b', code_to_exec))
    has_footer_access_8k2 = bool(re.search(r'\.footer\b', code_to_exec))

    if (has_doc_8k2 and has_sections_8k2 and
        (has_header_access_8k2 or has_footer_access_8k2)):
        logger.info("修正8k2: 检测到页眉/页脚裸代码模式（doc.sections.header/footer），准备重定向")

        # ===== 四级路由（优先级从高到低）=====
        # 分支D: 删除首页页眉页脚 -> remove_first_page_header_footer() 【新增】
        # 分支C: 分节页码 -> set_section_page_numbers()
        # 分支A: 带横线页眉 -> set_header_with_border()
        # 分支B: 普通页眉页脚 -> set_header_footer()

        # ===== 分支D检测: 是否为"删除首页页眉页脚"场景（优先级最高） =====
        _is_remove_first_page_hf = False
        if original_instruction:
            _remove_first_patterns = [
                r'删除[^。]{0,15}(?:首页|第一页)[^。]{0,10}(?:的)?(?:页眉|页脚|页眉和?页脚)',
                r'清除[^。]{0,15}(?:首页|第一页)[^。]{0,10}(?:的)?(?:页眉|页脚|页眉和?页脚)',
                r'(?:首页|第一页)[^。]{0,5}(?:不要|去掉|移除|清除|删除|无)[^。]{0,10}(?:页眉|页脚)',
                r'首页[^(页眉)]*(?:无|不显示|空白)[^。]*(?:页眉|页脚)',
            ]
            for _rp in _remove_first_patterns:
                try:
                    if re.search(_rp, original_instruction, re.IGNORECASE | re.DOTALL):
                        _is_remove_first_page_hf = True
                        logger.info("修正8k2: 检测到'删除首页页眉页脚'意图，路由到 remove_first_page_header_footer()")
                        break
                except re.error:
                    pass

        # 也检查代码中的 clear / remove 关键字作为辅助信号
        if not _is_remove_first_page_hf:
            _code_clear_indicators = ['clear_content', 'clear()', '\.clear\b', 'remove']
            _has_code_clear = any(ci in code_to_exec for ci in _code_clear_indicators)
            if _has_code_clear and original_instruction:
                _has_home_kw = any(kw in original_instruction for kw in ['首页', '第一页', '目录页'])
                _has_hf_kw = any(kw in original_instruction for kw in ['页眉', '页脚', 'header', 'footer'])
                if _has_home_kw and _has_hf_kw:
                    _is_remove_first_page_hf = True
                    logger.info("修正8k2: 代码含clear+指令含首页页眉→路由到 remove_first_page_header_footer()")

        # ===== 分支C检测: 是否为"分节页码"场景（优先级最高）=====
        page_number_keywords = [
            '页码', '编页码', '设置页码', '分节.*页码',
            '罗马数字', '阿拉伯数字', 'roman', 'arabic',
            'PAGE \\\\\\* Roman', 'PAGE \\\\\\* Arabic',
            'fldChar', 'instrText.*PAGE',
        ]
        is_page_number_instruction = False
        for pn_kw in page_number_keywords:
            try:
                if re.search(pn_kw, code_to_exec, re.IGNORECASE):
                    is_page_number_instruction = True
                    break
                if original_instruction and re.search(pn_kw, original_instruction, re.IGNORECASE):
                    is_page_number_instruction = True
                    break
            except re.error:
                # 非正则关键词用简单 in 匹配
                safe_kw = pn_kw.replace('\\', '')
                if safe_kw in code_to_exec.lower():
                    is_page_number_instruction = True
                    break
                if original_instruction and safe_kw in original_instruction.lower():
                    is_page_number_instruction = True
                    break

        # 进一步确认：如果代码中有 fldChar/instrText/PAGE 域代码结构，肯定是页码场景
        if not is_page_number_instruction:
            domain_code_indicators = ['fldChar', 'instrText', 'w:fldCharType']
            is_page_number_instruction = any(
                kw in code_to_exec for kw in domain_code_indicators
            )

        # ===== 分支A/B检测: 是否为"带横线页眉"场景 =====
        border_keywords = ['横线', '下划线', 'bottom', 'underline', 'border',
                           'w:bottom', 'pBdr']
        is_border_header = any(
            kw in code_to_exec.lower() for kw in border_keywords
        )
        # 也检查用户原始指令中是否提到横线
        if original_instruction:
            is_border_header = is_border_header or any(
                kw in original_instruction.lower() for kw in border_keywords
            )

        # DEBUG

        # 提取文件路径（三级回退）
        fp = None
        path_m = re.search(r'Document\s*\(\s*([r]?["\']([^"\']+)["\'])', code_to_exec)
        if path_m:
            fp = path_m.group(2).replace('\\', '/')
        else:
            var_m = re.search(r'doc\s*=\s*Document\s*\((\w+)\)', code_to_exec)
            if var_m:
                vname = var_m.group(1)
                vdef_m = re.search(re.escape(vname) + r'\s*=\s*[r]?["\']([^"\']+)["\']', code_to_exec)
                if vdef_m:
                    fp = vdef_m.group(1).replace('\\', '/')
                else:
                    param_m = re.search(
                        r'def\s+\w+\s*\([^)]*' + re.escape(vname) + r'[^)]*\)\s*:',
                        code_to_exec
                    )
                    if param_m:
                        fdef_m = re.search(r'def\s+(\w+)\s*\(', code_to_exec)
                        if fdef_m:
                            fname = fdef_m.group(1)
                            call_pat = (
                                re.escape(fname) +
                                r'\s*\(\s*([r]?(?:["\'])([^"\']+)(?:["\']))'
                            )
                            call_m = re.search(call_pat, code_to_exec)
                            if call_m:
                                fp = call_m.group(2).replace('\\', '/')

        if not fp:
            logger.warning("修正8k2: 无法提取文件路径，跳过页眉页脚重定向")
        else:
            # 提取页眉文本（增强版：支持add_run模式）
            header_text = _extract_header_footer_text_8k2(
                code_to_exec, ['header_paragraph', 'hp', 'header'])
            # 提取页脚文本
            footer_text = _extract_header_footer_text_8k2(
                code_to_exec, ['footer_paragraph', 'fp', 'footer'])

            # 反转义
            header_text = re.sub(r'\{\{(\w+)\}\}', r'{\1}', header_text)
            footer_text = re.sub(r'\{\{(\w+)\}\}', r'{\1}', footer_text)


            has_we = bool(re.search(r'\bword_engine\s*=\s*WordEngine\s*\(', code_to_exec))
            doc_pos_match = re.search(r'^(\s*)doc\s*=\s*Document\s*\(', code_to_exec, re.MULTILINE)
            if not doc_pos_match:
                logger.warning("修正8k2: 无法定位 doc=Document 位置，跳过重定向")
            else:
                base_ind = doc_pos_match.group(1)
                lines_before = []
                if not has_we:
                    lines_before.append(base_ind + "word_engine = WordEngine()")

                # ===== 分支D：删除首页页眉页脚 -> remove_first_page_header_footer() =====
                if _is_remove_first_page_hf:
                    # 从指令中提取目标section（默认Section 0=首页所在section）
                    _remove_target_sec = 0  # 默认
                    for _rsec_name, _rsec_val in [
                        ('摘要', 0), ('目录', 0), ('首页', 0),
                        ('正文', 1), ('绪论', 1),
                    ]:
                        if _rsec_name in original_instruction:
                            # 但如果指令说的是"删除首页"，那一定是section 0，不管其他区域名
                            break

                    # 检测是否需要页码调整（"调整"/"前移"等关键词）
                    _adjust_pn = False
                    if original_instruction:
                        _adj_patterns = [
                            r'页码[^。]{0,10}(?:调整|前移|减一|向前移|-1)',
                            r'(?:调整|修改)[^。]{0,15}页码',
                            r'后续[^。]{0,5}页码[^。]{0,10}(?:从.*?开始|重新编号)',
                            r'补偿[^。]{0,5}页码',
                        ]
                        for _ap in _adj_patterns:
                            try:
                                if re.search(_ap, original_instruction, re.IGNORECASE | re.DOTALL):
                                    _adjust_pn = True
                                    break
                            except re.error:
                                pass

                    _remove_args = [f'"{fp}"']
                    if _adjust_pn:
                        _remove_args.append('adjust_start_number=True')
                        logger.info("修正8k2: 删除首页+启用页码调整(前移1位)")
                    _remove_args.append(f'target_section_index={_remove_target_sec}')

                    # 【关键】检测 def wrapper 场景（与分支C/fallback一致）
                    _rm_def_wrapper = None
                    if doc_pos_match:
                        _rm_code_before_raw_rm2 = code_to_exec[:doc_pos_match.start()]
                        _rm_def_lines_rm2 = _rm_code_before_raw_rm2.split('\n')
                        for _dlr2 in reversed(_rm_def_lines_rm2):
                            _dmr2 = re.match(r'^(\s*)def\s+(\w+)\s*\(', _dlr2)
                            if _dmr2 and len(_dmr2.group(1)) < len(base_ind):
                                _rm_def_wrapper = _dmr2.group(2)
                                break

                    if _rm_def_wrapper:
                        # 函数包装场景：引擎调用提升到模块顶层（完整替换，不保留原函数体）
                        logger.info(
                            f"修正8k2: 删除首页检测到函数包装({_rm_def_wrapper})，"
                            f"将引擎调用提升到模块顶层"
                        )
                        _rm_def_start = code_to_exec.find(f'def {_rm_def_wrapper}')
                        _rm_code_before_top = code_to_exec[:_rm_def_start].rstrip('\n')
                        # 【修复】完整替换模式：只从 def 之前提取 import / 字面量赋值，
                        # 不提取函数体内的代码（那些代码引用 Document/doc 等未定义名称，
                        # 且功能已被引擎方法完全替代）
                        _rm_remaining_top = []
                        for _bfr_line in _rm_code_before_top.split('\n'):
                            _bfst = _bfr_line.strip()
                            if not _bfst or _bfst.startswith('#'):
                                continue
                            # 只保留 import 语句和纯字面量赋值（path='xxx' 等）
                            if (_bfst.startswith('import ') or _bfst.startswith('from ') or
                                    re.match(r'\w+\s*=\s*[\'"]', _bfst)):
                                _rm_remaining_top.append(_bfr_line)

                        rm_call_top = []
                        if not has_we:
                            rm_call_top.append("word_engine = WordEngine()")
                        rm_call_top.extend([
                            f"status, result_path, msg = word_engine.remove_first_page_header_footer(",
                            f"    {', '.join(_remove_args)}",
                            f")",
                            f'if status == "success":',
                            f'    print(f"首页页眉页脚已删除: {{result_path}}")',
                            'else:',
                            f'    print(f"失败: {{msg}}")',
                        ])
                        hf_call_lines = rm_call_top + _rm_remaining_top
                        # 标记需要特殊替换（def前代码+顶层调用+剩余代码）
                        base_ind = ""  # 重置缩进
                    else:
                        hf_call_lines = [
                            f"{base_ind}status, result_path, msg = word_engine.remove_first_page_header_footer(",
                            f"{base_ind}    {', '.join(_remove_args)}",
                            f"{base_ind})",
                            f"{base_ind}if status == \"success\":",
                            f"{base_ind}    print(f\"首页页眉页脚已删除: {{result_path}}\")",
                            f"{base_ind}else:",
                            f"{base_ind}    print(f\"失败: {{msg}}\")"
                        ]
                    log_method = (f"remove_first_page_header_footer("
                                  f"adjust={_adjust_pn}, target={_remove_target_sec})")
                    # 标记def wrapper已完全替换，跳过后续标准替换逻辑
                    _branch_d_def_wrapper_done = _rm_def_wrapper is not None

                elif is_page_number_instruction:
                    # ===== 分支C：分节页码 -> set_section_page_numbers()（优先级最高）=====
                    
                    # --- 步骤0：检测是否为纯阿拉伯目标模式 ---
                    # 场景："给正文部分用阿拉伯数字编页码" → first_section_roman=False, target_section_index=1
                    _arabic_target_idx = -1
                    _is_arabic_only_target = False
                    
                    if original_instruction:
                        _arab_indicators = ['阿拉伯', 'arabic', '1\s*2\s*3', '1 2 3']
                        _has_arabic_keyword = any(
                            re.search(ai, original_instruction, re.IGNORECASE)
                            for ai in _arab_indicators
                        )
                        _has_roman_keyword = any(
                            re.search(ri, original_instruction, re.IGNORECASE)
                            for ri in ['罗马', r'(?<!New\s)(?<!Times\s)\b[Rr]oman\b(?!\s*[Nn]ew)',
                                       r'I\s+II\s+III', r'I,II,III']
                        )
                        
                        # 有"阿拉伯"关键词 且 没有"罗马"关键词 → 可能是阿拉伯目标模式
                        if _has_arabic_keyword and not _has_roman_keyword:
                            # 从指令提取区域名，映射到section index
                            _ARABIC_REGION_MAP = {
                                '摘要': 0, '目录': 0,
                                '正文': 1, '绪论': 1,
                                '致谢': -1, '参考文献': -1, '附录': -1,
                            }
                            for _ar_name, _ar_sec in _ARABIC_REGION_MAP.items():
                                if _ar_name in original_instruction:
                                    if _ar_sec >= 0:
                                        _arabic_target_idx = _ar_sec
                                    _is_arabic_only_target = True
                                    logger.info(
                                        f"修正8k2: 检测到纯阿拉伯目标模式 "
                                        f"(区域='{_ar_name}'→target_section_index={_arabic_target_idx})"
                                    )
                                    break

                    # --- 步骤1：判断是否需要混合页码模式（罗马/阿拉伯混合）---
                    roman_indicators = ['罗马', r'(?<!New\s)(?<!Times\s)\b[Rr]oman\b(?!\s*[Nn]ew)', 'I II III']
                    use_roman = False
                    for ri in roman_indicators:
                        try:
                            if re.search(ri, code_to_exec, re.IGNORECASE):
                                use_roman = True
                                break
                            if original_instruction and re.search(ri, original_instruction, re.IGNORECASE):
                                use_roman = True
                                break
                        except re.error:
                            safe_ri = ri.replace('\\', '')
                            if safe_ri in code_to_exec.lower():
                                use_roman = True
                                break
                            if original_instruction and safe_ri in original_instruction.lower():
                                use_roman = True
                                break

                    # 纯阿拉伯目标模式下强制关闭罗马模式
                    if _is_arabic_only_target:
                        use_roman = False

                    # --- 步骤2：语义区域映射（核心增强） ---
                    # 从用户指令中提取目标区域名（摘要/正文/目录等），
                    # 映射到正确的 section index 和页码格式
                    _rsec_idx = 0  # 默认第一个section用罗马数字（传统假设）
                    _target_region = None  # 检测到的区域名

                    # 区域名→section index 的标准映射表（论文文档惯例）
                    # 大多数论文: Section0=前置(摘要/目录等), Section1=正文及之后
                    _REGION_SECTION_MAP = {
                        '摘要': 0,
                        '目录': 0,
                        '致谢': -1,   # 通常在最后
                        '参考文献': -1,
                        '附录': -1,
                        '正文': 1,
                        '绪论': 1,    # 绪论通常属于正文section
                    }

                    if use_roman and original_instruction:
                        # 【优先级1】显式区域名 + 罗马数字 → 直接查表映射
                        for _region_name, _sec_idx in _REGION_SECTION_MAP.items():
                            if _region_name in original_instruction:
                                # 用户明确说了这个区域名
                                _roman_region_patterns = [
                                    rf'{_region_name}[^。]{0,20}(?:部分|[^。]{0,10})'
                                    r'(?:用|设置|加上|编|的)\s*(?:罗马|Roman|I\s+II)',
                                    rf'(?:给|对|为)[^。]{0,15}{_region_name}'
                                    r'[^。，]{0,15}(?:设|加|编)[^。]*?(?:页码)[^。]*?罗',
                                    rf'{_region_name}[^。]{0,30}罗马',
                                ]
                                for _rp in _roman_region_patterns:
                                    try:
                                        if re.search(_rp, original_instruction, re.IGNORECASE | re.DOTALL):
                                            if _sec_idx >= 0:
                                                _rsec_idx = _sec_idx
                                            _target_region = _region_name
                                            logger.info(
                                                f"修正8k2: 语义映射 '{_region_name}' "
                                                f"→ roman_section_index={_rsec_idx}"
                                            )
                                            break
                                    except re.error:
                                        pass
                                if _target_region:
                                    break

                        # 【优先级2】旧的"正文罗马"模式（向后兼容）
                        if not _target_region:
                            body_roman_patterns = ['正文部分.*罗马', '正文.*用罗马',
                                                   '第二.?section', 'section\s*1.*罗',
                                                   '第2节.*罗']
                            for bp in body_roman_patterns:
                                try:
                                    if re.search(bp, original_instruction, re.IGNORECASE | re.DOTALL):
                                        _rsec_idx = 1
                                        _target_region = '正文'
                                        break
                                except re.error:
                                    pass

                    # --- 步骤3：提取页码字体 ---
                    pn_font_name = _extract_font_name_8k2(code_to_exec)
                    tnr_m = re.search(r'Times\s*New\s*Roman', code_to_exec, re.IGNORECASE)
                    if tnr_m:
                        pn_font_name = "Times New Roman"
                    elif original_instruction and re.search(r'Times\s*New\s*Roman', original_instruction, re.IGNORECASE):
                        pn_font_name = "Times New Roman"

                    # --- 步骤4：提取页码字号（支持中文小五/五号等 + Pt(N)） ---
                    _pn_font_size = _extract_font_size_8k2(code_to_exec)
                    # 同时从指令和原始代码中搜索中文字号名（优先级高于Pt(N)）
                    _search_scope = (original_instruction or '') + '\n' + code_to_exec
                    _cn_sizes = [
                        ('初号', 42), ('小初', 36),
                        ('一号', 26), ('小一', 24),
                        ('二号', 22), ('小二', 18),
                        ('三号', 16), ('小三', 15),
                        ('小四', 12), ('四号', 14),
                        ('小五', 9), ('五号', 10.5),
                        ('六号', 7.5), ('小六', 6.5),
                        ('七号', 5.5), ('八号', 5),
                    ]
                    for _cn_name, _cn_pt in _cn_sizes:
                        if re.search(re.escape(_cn_name), _search_scope):
                            _pn_font_size = _cn_pt
                            break

                    # --- 步骤5：构建调用参数 ---
                    _extra_args = [
                        f"{base_ind}    first_section_roman={'True' if use_roman else 'False'},",
                        f"{base_ind}    footer_font_name=\"{pn_font_name}\",",
                        f"{base_ind}    footer_font_size={_pn_font_size},",
                    ]
                    if use_roman and _rsec_idx != 0:
                        _extra_args.append(f"{base_ind}    roman_section_index={_rsec_idx},")
                    
                    # 【v4】纯阿拉伯目标模式参数
                    if _is_arabic_only_target and _arabic_target_idx >= 0:
                        _extra_args.append(
                            f"{base_ind}    target_section_index={_arabic_target_idx},"
                        )

                    # --- 步骤6：检测"只要指定section，其余不动"意图 ---
                    # 用户说"只给摘要设页码/不要动正文/不要影响其他" → other_sections_arabic=False
                    if use_roman and original_instruction:
                        _only_target_patterns = [
                            # 显式排除词（原有）
                            r'只[给为].*?(?:摘要|目录|正文).*?页码',
                            r'(?:摘要|正文).*?页码.*?(?:不要|不用|别)[^。]*动',
                            r'(?:不要|不用|别)[^。]*动.*?(?:其他|剩余|其余|正文)',
                            r'只[设加].*?(?:摘要|部分)',
                            r'^[^。]*?单独[^。]*?(?:摘要|正文)',
                            r'(?:摘要|正文)[^。]*?(?:即可|就好|就行)',
                            # 隐式单section意图（新增）：用户说"摘要部分..."本身就暗示只改这一部分
                            r'(?:摘要|目录|正文|附录|致谢|参考文献)[^。，,]*?部分[^。，,]*?(?:用|设置|添加|加上|编|的)\s*页码',
                            r'(?:给|对|为)[^。]{0,20}(?:摘要|正文|目录|附录)[^。，,]{0,10}(?:设置|加|设|编)[^。]*?页码[^。]*?(?:格式)?[，。]?\s*$',
                            r'^[^。]*?(?:摘要|正文|目录)[^。，,]*?页码[^。]*?[，。]\s*(?!.*?(?:以及|和|同时|并且|也))',
                        ]
                        _only_target = False
                        for _otp in _only_target_patterns:
                            try:
                                if re.search(_otp, original_instruction, re.IGNORECASE | re.DOTALL):
                                    _only_target = True
                                    break
                            except re.error:
                                pass
                        if _only_target:
                            _extra_args.append(
                                f"{base_ind}    other_sections_arabic=False,"
                            )
                            logger.info("修正8k2: 检测到'只设指定section'意图，other_sections_arabic=False")

                    # 【v5】提取目标区域关键词（用于 set_page_numbers 精准定位）
                    _target_region_keyword = None
                    if original_instruction:
                        for _region_kw in ['摘要', '目录', '正文', '附录', '致谢']:
                            if re.search(_region_kw, original_instruction):
                                _target_region_keyword = _region_kw
                                break

                    # 构建 set_page_numbers 调用（统一使用 win32com 方法）
                    _pn_call_extra = [
                        f"{base_ind}    number_format=\"{'roman' if use_roman else 'arabic'}\",",
                        f"{base_ind}    font_name=\"{pn_font_name}\",",
                        f"{base_ind}    font_size_pt={_pn_font_size},",
                    ]
                    # 指定目标区域（精准定位，不动其他区域）
                    if _target_region_keyword:
                        _pn_call_extra.append(
                            f"{base_ind}    target_region=\"{_target_region_keyword}\","
                        )
                    elif _only_target:
                        # 有"只设/不要动"意图但没明确区域名 → 只操作第1节
                        _pn_call_extra.append(
                            f"{base_ind}    target_region=\"摘要\","
                        )

                    hf_call_lines = [
                        f"{base_ind}status, result_path, msg = word_engine.set_page_numbers(",
                        f"{base_ind}    \"{fp}\",",
                        *_pn_call_extra,
                        f"{base_ind})",
                        f"{base_ind}if status == \"success\":",
                        f"{base_ind}    print(f\"页码格式设置完成: {{result_path}}\")",
                        f"{base_ind}else:",
                        f"{base_ind}    print(f\"失败: {{msg}}\")"
                    ]
                    log_method = (f"set_page_numbers("
                                  f"format={'roman' if use_roman else 'arabic'}, "
                                  f"font={pn_font_name}, size={_pn_font_size}"
                                  + (f", region={_target_region_keyword}" if _target_region_keyword else "")
                                  + ")")
                elif is_border_header and header_text:
                    # ===== 分支A：带横线页眉 -> set_header_with_border() =====
                    font_name = _extract_font_name_8k2(code_to_exec)
                    font_size = _extract_font_size_8k2(code_to_exec)
                    # 回退：从用户指令中提取字体/字号
                    if not font_name or font_name == "宋体":
                        _common_fonts = ['宋体', '黑体', '楷体', '仿宋', '微软雅黑',
                                        'Times New Roman', 'Arial']
                        for _cf in _common_fonts:
                            if original_instruction and _cf.lower() in original_instruction.lower():
                                font_name = _cf
                                break
                    _inst_font_size = None
                    if original_instruction:
                        _hf_cn_sizes = [
                            ('小四', 12), ('四号', 14), ('小五', 9),
                            ('五号', 10.5), ('三号', 16), ('小三', 15),
                        ]
                        for _cns, _cnv in _hf_cn_sizes:
                            if re.search(re.escape(_cns), original_instruction):
                                _inst_font_size = _cnv
                                break
                    if _inst_font_size is not None:
                        font_size = _inst_font_size

                    hf_call_lines = [
                        f"{base_ind}status, result_path, msg = word_engine.set_header_with_border(",
                        f"{base_ind}    \"{fp}\",",
                        f"{base_ind}    header_text=\"{header_text}\",",
                        f"{base_ind}    font_name=\"{font_name}\",",
                        f"{base_ind}    font_size_pt={font_size}",
                        f"{base_ind})",
                        f"{base_ind}if status == \"success\":",
                        f"{base_ind}    print(f\"带横线页眉设置完成: {{result_path}}\")",
                        f"{base_ind}else:",
                        f"{base_ind}    print(f\"失败: {{msg}}\")"
                    ]
                    log_method = f"set_header_with_border(header=\"{header_text}\", font_name=\"{font_name}\", font_size_pt={font_size})"
                else:
                    # ===== 分支B：普通页眉页脚 -> set_header_footer() =====
                    # 【保护】当header_text和footer_text都为空时，跳过重定向
                    # 避免"空参数覆盖"导致原有页眉页脚被清空
                    if not header_text and not footer_text:
                        logger.warning(
                            "修正8k2: 页眉页脚内容提取失败，跳过重定向（避免覆盖原有内容）。"
                            "LLM代码可能涉及复杂的多章节页眉场景，当前引擎仅支持统一页眉。"
                        )
                        _skip_8k2_replacement = True  # 标记跳过后续替换
                    else:
                        hf_args = [f'"{fp}"']
                        if header_text or footer_text:
                            hf_args.append(f'header_text="{header_text}"')
                            hf_args.append(f'footer_text="{footer_text}"')
                        # 提取并传递字体/字号
                        _b_font = _extract_font_name_8k2(code_to_exec)
                        if not _b_font:
                            for _bf in ['宋体', '黑体', '楷体', '仿宋', '微软雅黑']:
                                if original_instruction and _bf.lower() in original_instruction.lower():
                                    _b_font = _bf
                                    break
                        if _b_font:
                            hf_args.append(f'font_name="{_b_font}"')
                        _b_size = _extract_font_size_8k2(code_to_exec)
                        # 从指令中搜索中文字号
                        if original_instruction:
                            for _bsn, _bsv in [('小五',9),('五号',10.5),('小四',12),('四号',14)]:
                                if re.search(re.escape(_bsn), original_instruction):
                                    _b_size = _bsv
                                    break
                        hf_args.append(f'font_size={_b_size}')

                        hf_call_lines = [
                            f"{base_ind}status, result_path, msg = word_engine.set_header_footer(",
                            f"{base_ind}    {', '.join(hf_args)}",
                            f"{base_ind})",
                            f"{base_ind}if status == \"success\":",
                            f"{base_ind}    print(f\"页眉页脚设置完成: {{result_path}}\")",
                            f"{base_ind}else:",
                            f"{base_ind}    print(f\"失败: {{msg}}\")"
                        ]
                        log_method = f"set_header_footer(header=\"{header_text}\", footer=\"{footer_text}\")"

                # 替换从 doc=Document 到 doc.save 的整个块
                # 【保护】检查是否跳过替换
                _skip_8k2_replacement = '_skip_8k2_replacement' in dir() and _skip_8k2_replacement
                if _skip_8k2_replacement:
                    logger.info("修正8k2: 已跳过代码替换，保留原始LLM代码")
                elif '_branch_d_def_wrapper_done' in dir() and _branch_d_def_wrapper_done:
                    code_to_exec = '\n'.join(hf_call_lines) + '\n'
                    logger.info(f"修正8k2: 页眉已重定向到 {log_method}（def wrapper完整替换）")
                else:
                    start_p = doc_pos_match.start()
                    code_bef = code_to_exec[:start_p].rstrip('\n')
                    after_block = code_to_exec[start_p:]
                    save_m = re.search(r'doc\.save\s*\([^)]+\)', after_block)
                    if save_m:
                        after_save = after_block[save_m.end():]
                    else:
                        after_save = ""

                    # 保留后续函数调用等有意义代码
                    remaining = []
                    for al in after_save.split('\n'):
                        als = al.strip()
                        if not als or als.startswith('#'):
                            continue
                        # 匹配函数调用：foo() 或 x = foo()
                        if re.match(r'(?:\w+\s*=)?\s*\w+\s*\(', als) and 'Document' not in als and 'doc.' not in als:
                            remaining.append(al)
                            continue
                        # 【修复】保留纯字面量赋值（如 path='xxx', name='yyy'），
                        # 这些是中间变量，后续的函数调用可能引用它们
                        if re.match(r'\w+\s*=\s*[\'"]', als) or re.match(r'\w+\s*=\s*\d+', als):
                            remaining.append(al)
                            continue
                        break

                    all_new = lines_before + hf_call_lines
                    if remaining:
                        all_new.extend(remaining)

                    code_to_exec = code_bef + '\n' + '\n'.join(all_new) + '\n'
                    logger.info(f"修正8k2: 页眉已重定向到 {log_method}")

    # ===== 8k2 兜底检测：指令驱动的页码重定向（无 .sections/.header/.footer 的裸代码）=====
    # 场景：LLM生成"假页码"代码（用 doc.paragraphs 遍历+add_run 拼接页码文本），
    #       完全没有 .sections / .header / .footer 访问，导致主8k2块漏判，
    #       错误代码（如 qn/Pt/WD_PARAGRAPH_ALIGNMENT 未定义）直接进入执行环境。
    # 触发条件：
    #   1. 用户指令包含页码关键词
    #   2. 代码中存在 doc = Document(path)
    #   3. 主8k2块未触发（即上面的 if 块没有执行替换）
    _fallback_pn_triggered = False
    if original_instruction:
        _fallback_pn_keywords = [
            '设置页码', '编页码', '添加页码',
            '页码.*罗马', '页码.*阿拉伯',
            '罗马数字.*页码', 'arabic.*page',
        ]
        _is_fallback_pn = False
        for _fpn_kw in _fallback_pn_keywords:
            try:
                if re.search(_fpn_kw, original_instruction, re.IGNORECASE | re.DOTALL):
                    _is_fallback_pn = True
                    break
            except re.error:
                pass
        if not _is_fallback_pn:
            # 也检查简单的关键词匹配
            for _fpn_simple in ['页码', '编页码']:
                if _fpn_simple in original_instruction:
                    _is_fallback_pn = True
                    break

        if _is_fallback_pn:
            # 检查代码中有 doc=Document 但主8k2未处理过
            _fb_has_doc = bool(re.search(r'\bdoc\s*=\s*Document\s*\(', code_to_exec))
            _fb_has_set_section = bool(re.search(r'set_section_page_numbers', code_to_exec))
            if _fb_has_doc and not _fb_has_set_section:
                logger.info("修正8k2-兜底: 指令含页码关键词但代码无.sections/.header/.footer，触发指令驱动重定向")

                # 提取文件路径（四级回退：字面量 → 局部变量赋值 → 函数调用参数 → 用户指令）
                _fb_fp = None
                # 1) Document("literal_path") 字面量
                _fb_path_m = re.search(r'Document\s*\(\s*([r]?["\']([^"\']+)["\'])', code_to_exec)
                if _fb_path_m:
                    _fb_fp = _fb_path_m.group(2).replace('\\', '/')
                else:
                    # 2) doc = Document(var_name); var_name = "path"
                    _fb_var_m = re.search(r'doc\s*=\s*Document\s*\((\w+)\)', code_to_exec)
                    if _fb_var_m:
                        _fb_vname = _fb_var_m.group(1)
                        _fb_vdef_m = re.search(
                            re.escape(_fb_vname) + r'\s*=\s*[r]?["\']([^"\']+)["\']',
                            code_to_exec
                        )
                        if _fb_vdef_m:
                            _fb_fp = _fb_vdef_m.group(1).replace('\\', '/')
                        else:
                            # 3) var_name是函数参数：从函数调用处提取
                            _fb_fdef_m = re.search(r'def\s+(\w+)\s*\([^)]*' + re.escape(_fb_vname) + r'[^)]*\)\s*:', code_to_exec)
                            if _fb_fdef_m:
                                _fb_fname = _fb_fdef_m.group(1)
                                _fb_call_pat = (
                                    r'(?:^|\n)(?!\s*def\b)' + re.escape(_fb_fname) +
                                    r'\s*\(\s*([r]?(?:["\'])([^"\']+)(?:["\']))'
                                )
                                _fb_call_m = re.search(_fb_call_pat, code_to_exec, re.MULTILINE)
                                if _fb_call_m:
                                    _fb_fp = _fb_call_m.group(2).replace('\\', '/')
                # 4) 最终回退：从用户原始指令中提取 .docx 路径
                if not _fb_fp and original_instruction:
                    _fb_instr_path_m = re.search(
                        r'([A-Z]:[/\\][^\s\n]+\.(?:docx|doc))',
                        original_instruction,
                        re.IGNORECASE
                    )
                    if _fb_instr_path_m:
                        _fb_fp = _fb_instr_path_m.group(1).replace('\\', '/')

                if _fb_fp:
                    # ===== fallback分支D检测：删除首页页眉页脚 =====
                    _fb_is_remove_first = False
                    if original_instruction:
                        _fb_remove_patterns = [
                            r'删除[^。]{0,15}(?:首页|第一页)[^。]{0,10}(?:的)?(?:页眉|页脚|页眉和?页脚)',
                            r'清除[^。]{0,15}(?:首页|第一页)[^。]{0,10}(?:的)?(?:页眉|页脚|页眉和?页脚)',
                            r'(?:首页|第一页)[^。]{0,5}(?:不要|去掉|移除|清除|删除)[^。]{0,10}(?:页眉|页脚)',
                        ]
                        for _fb_rp in _fb_remove_patterns:
                            try:
                                if re.search(_fb_rp, original_instruction, re.IGNORECASE | re.DOTALL):
                                    _fb_is_remove_first = True
                                    logger.info("修正8k2-兜底: 检测到删除首页页眉页脚意图")
                                    break
                            except re.error:
                                pass

                        # 辅助信号：代码含clear + 指令含首页
                        if not _fb_is_remove_first:
                            if any(ci in code_to_exec for ci in ['clear_content', 'clear()', '\.clear\b']):
                                if any(kw in original_instruction for kw in ['首页', '第一页', '目录页']):
                                    if any(kw in original_instruction for kw in ['页眉', '页脚']):
                                        _fb_is_remove_first = True
                                        logger.info("修正8k2-兜底: clear+首页→remove_first_page")

                    if _fb_is_remove_first:
                        _fb_adjust_pn = False
                        if original_instruction:
                            _fb_adj_kw = ['调整.*?页码', '前移.*?页码', '补偿.*?页码']
                            for _fap in _fb_adj_kw:
                                try:
                                    if re.search(_fap, original_instruction, re.IGNORECASE):
                                        _fb_adjust_pn = True
                                        break
                                except re.error:
                                    pass

                        _fb_rmf_args = [f'"{_fb_fp}"']
                        if _fb_adjust_pn:
                            _fb_rmf_args.append('adjust_start_number=True')
                        _fb_rmf_args.append('target_section_index=0')

                        # 构建 remove_first_page_header_footer 调用（def wrapper场景同样提升到顶层）
                        _fb_doc_pos_fallback = re.search(
                            r'^(\s*)doc\s*=\s*Document\s*\(', code_to_exec, re.MULTILINE
                        )
                        _fb_indent_rm = _fb_doc_pos_fallback.group(1) if _fb_doc_pos_fallback else ''
                        _fb_def_wrapper_rm = None
                        if _fb_doc_pos_fallback:
                            _fb_before_raw_rm = code_to_exec[:_fb_doc_pos_fallback.start()]
                            _fb_dl_rm = _fb_before_raw_rm.split('\n')
                            for _dlr in reversed(_fb_dl_rm):
                                _dmr = re.match(r'^(\s*)def\s+(\w+)\s*\(', _dlr)
                                if _dmr and len(_dmr.group(1)) < len(_fb_indent_rm):
                                    _fb_def_wrapper_rm = _dmr.group(2)
                                    break

                        if _fb_def_wrapper_rm:
                            # 函数包装场景：引擎调用提升到顶层（完整替换，不保留原函数体）
                            logger.info(
                                f"修正8k2-兜底: 删除首页检测到函数包装({_fb_def_wrapper_rm})，"
                                f"将引擎调用提升到模块顶层"
                            )
                            _fb_code_start_rm = code_to_exec.find(f'def {_fb_def_wrapper_rm}')
                            _fb_code_before_rm = code_to_exec[:_fb_code_start_rm].rstrip('\n')
                            # 【修复】完整替换模式：只提取 def 之前的 import / 字面量赋值，
                            # 不提取函数体内代码（功能已被引擎方法完全替代，
                            # 且内部代码引用 Document/doc 等未定义名称）
                            _fb_remaining_rm = []
                            for _bfr_line_fb in _fb_code_before_rm.split('\n'):
                                _bfst_fb = _bfr_line_fb.strip()
                                if not _bfst_fb or _bfst_fb.startswith('#'):
                                    continue
                                if (_bfst_fb.startswith('import ') or
                                        _bfst_fb.startswith('from ') or
                                        re.match(r'\w+\s*=\s*[\'"]', _bfst_fb)):
                                    _fb_remaining_rm.append(_bfr_line_fb)

                            # 关键：重置缩进为空，确保引擎调用在模块顶层
                            _fb_top_indent = ""
                            rm_call_lines = []
                            if not has_we:
                                rm_call_lines.append(f"{_fb_top_indent}word_engine = WordEngine()")
                            rm_call_lines.extend([
                                f"{_fb_top_indent}status, result_path, msg = word_engine.remove_first_page_header_footer(",
                                f"{_fb_top_indent}    {', '.join(_fb_rmf_args)}",
                                f"{_fb_top_indent})",
                                f"{_fb_top_indent}if status == \"success\":",
                                f"{_fb_top_indent}    print(f\"首页页眉页脚已删除: {{result_path}}\")",
                                f"{_fb_top_indent}else:",
                                f"{_fb_top_indent}    print(f\"失败: {{msg}}\")",
                            ])
                            new_code_8k2 = ('\n'.join(rm_call_lines + _fb_remaining_rm) + '\n')
                        else:
                            rm_call_lines = [
                                f"{_fb_indent_rm}word_engine = WordEngine()",
                                f"{_fb_indent_rm}status, result_path, msg = word_engine.remove_first_page_header_footer(",
                                f"{_fb_indent_rm}    {', '.join(_fb_rmf_args)}",
                                f"{_fb_indent_rm})",
                                f"{_fb_indent_rm}if status == \"success\":",
                                f"{_fb_indent_rm}    print(f\"首页页眉页脚已删除: {{result_path}}\")",
                                f"{_fb_indent_rm}else:",
                                f"{_fb_indent_rm}    print(f\"失败: {{msg}}\")",
                            ]
                            new_code_8k2 = '\n'.join(rm_call_lines)
                        
                        logger.info(
                            f"修正8k2-兜底: 已重定向到 "
                            f"remove_first_page_header_footer(adjust={_fb_adjust_pn})"
                        )
                        code_to_exec = new_code_8k2

                    else:
                        # --- 参数提取（复用分支C逻辑） ---
                        _fb_roman_indicators = ['罗马', r'(?<!New\s)(?<!Times\s)\b[Rr]oman\b(?!\s*[Nn]ew)', 'I II III']
                    _fb_use_roman = False
                    for _ri in _fb_roman_indicators:
                        try:
                            if re.search(_ri, original_instruction, re.IGNORECASE):
                                _fb_use_roman = True
                                break
                            if re.search(_ri, code_to_exec, re.IGNORECASE):
                                _fb_use_roman = True
                                break
                        except re.error:
                            if _ri.replace('\\', '') in original_instruction.lower():
                                _fb_use_roman = True
                                break

                    # 【v4】fallback块：纯阿拉伯目标模式检测
                    _fb_arabic_target_idx = -1
                    _fb_is_arabic_only_target = False
                    _fb_target_region = None  # [Bug A修复] 初始化，防止Roman路径跳过Arabic块时未定义
                    
                    if not _fb_use_roman and original_instruction:
                        _fb_arab_kw = any(
                            re.search(ai, original_instruction, re.IGNORECASE)
                            for ai in ['阿拉伯', 'arabic', '1\s*2\s*3', '1 2 3']
                        )
                        if _fb_arab_kw:
                            _FB_ARABIC_REGION_MAP = {
                                '摘要': 0, '目录': 0,
                                '正文': 1, '绪论': 1,
                            }
                            for _far_name, _far_sec in _FB_ARABIC_REGION_MAP.items():
                                if _far_name in original_instruction:
                                    _fb_arabic_target_idx = _far_sec
                                    _fb_is_arabic_only_target = True
                                    _fb_target_region = _far_name
                                    logger.info(
                                        f"修正8k2-兜底: 纯阿拉伯目标模式 "
                                        f"(区域='{_far_name}'→target_section_index={_fb_arabic_target_idx})"
                                    )
                                    break

                            # 【Arabic保底】宽松区域提取
                            if not _fb_is_arabic_only_target and original_instruction:
                                _fb_arabic_fb_regions = ['正文', '绪论', '致谢', '附录', '参考文献']
                                for _fabr in _fb_arabic_fb_regions:
                                    if _fabr in original_instruction:
                                        _fabr_ctx_ok = True
                                        if _fabr == '附录' and '信息' in original_instruction:
                                            _fabr_ctx_ok = False
                                        if _fabr_ctx_ok:
                                            _fb_arabic_target_idx = _FB_ARABIC_REGION_MAP.get(_fabr, 1)
                                            _fb_is_arabic_only_target = True
                                            _fb_target_region = _fabr
                                            logger.info(f"修正8k2-兜底: [Arabic保底] 宽松匹配到 region='{_fabr}', idx={_fb_arabic_target_idx}")
                                            break

                    # roman_section_index：语义区域映射（与主块一致）
                    _fb_rsec_idx = 0
                    # _fb_target_region 已在上方 Arabic 路径中设置，此处不覆盖
                    _FB_REGION_MAP = {
                        '摘要': 0, '目录': 0,
                        '致谢': -1, '参考文献': -1, '附录': -1,
                        '正文': 1, '绪论': 1,
                    }
                    if _fb_use_roman and original_instruction:
                        # 【优先级1】语义区域名映射
                        for _fr_name, _fr_idx in _FB_REGION_MAP.items():
                            if _fr_name in original_instruction:
                                _fb_roman_pats = [
                                    rf'{_fr_name}[^。]{0,20}(?:部分|[^。]{0,10})'
                                    r'(?:用|设置|加上|编|的)\s*(?:罗马|Roman|I\s+II)',
                                    rf'(?:给|对|为)[^。]{0,15}{_fr_name}'
                                    r'[^。，]{0,15}(?:设|加|编)[^。]*?(?:页码)[^。]*?罗',
                                ]
                                for _frp in _fb_roman_pats:
                                    try:
                                        if re.search(_frp, original_instruction, re.IGNORECASE | re.DOTALL):
                                            if _fr_idx >= 0:
                                                _fb_rsec_idx = _fr_idx
                                            _fb_target_region = _fr_name
                                            logger.info(
                                                f"修正8k2-兜底: 语义映射 '{_fr_name}' "
                                                f"→ roman_section_index={_fb_rsec_idx}"
                                            )
                                            break
                                    except re.error:
                                        pass
                                if _fb_target_region:
                                    break

                        # 【优先级2】旧模式向后兼容
                        if not _fb_target_region:
                            _fb_body_patterns = ['正文部分.*罗马', '正文.*用罗马',
                                                 '第二.?section', '第2节.*罗']
                            for _bp in _fb_body_patterns:
                                try:
                                    if re.search(_bp, original_instruction, re.IGNORECASE | re.DOTALL):
                                        _fb_rsec_idx = 1
                                        _fb_target_region = '正文'
                                        break
                                except re.error:
                                    pass

                        # 【优先级3-保底】宽松区域提取
                        if not _fb_target_region and original_instruction:
                            _fb_fallback_regions = ['摘要', '正文', '目录', '致谢', '附录', '绪论']
                            for _fbr in _fb_fallback_regions:
                                if _fbr in original_instruction:
                                    _fbr_ctx_ok = True
                                    if _fbr == '目录' and '参考' in original_instruction:
                                        _fbr_ctx_ok = False
                                    if _fbr == '附录' and '信息' in original_instruction:
                                        _fbr_ctx_ok = False
                                    if _fbr_ctx_ok:
                                        _fb_target_region = _fbr
                                        _fb_rsec_idx = _FB_REGION_MAP.get(_fbr, 0)
                                        logger.info(f"修正8k2-兜底: [保底P3] 宽松匹配到 region='{_fbr}', idx={_fb_rsec_idx}")
                                        break

                    # 字体名
                    _fb_font_name = "Times New Roman"  # 页码默认字体
                    if re.search(r'Times\s*New\s*Roman', original_instruction, re.IGNORECASE):
                        _fb_font_name = "Times New Roman"
                    else:
                        for _cf in ['宋体', '黑体', '楷体', '微软雅黑']:
                            if _cf in original_instruction:
                                _fb_font_name = _cf
                                break
                    # 代码中的 font_name 赋值优先
                    _fb_code_fn_match = re.search(
                        r'font_name\s*=\s*["\']([^"\']+)["\']', code_to_exec, re.IGNORECASE
                    )
                    if _fb_code_fn_match:
                        _fb_font_name = _fb_code_fn_match.group(1)

                    # 字号（支持中文 + Pt值）
                    _fb_font_size = 9  # 默认小五
                    _fb_cn_matched = False  # 标志：是否匹配到中文字号
                    _fb_cn_sizes = [
                        ('初号', 42), ('小初', 36),
                        ('一号', 26), ('小一', 24),
                        ('二号', 22), ('小二', 18),
                        ('三号', 16), ('小三', 15),
                        ('小四', 12), ('四号', 14),
                        ('小五', 9), ('五号', 10.5),
                        ('六号', 7.5), ('小六', 6.5),
                        ('七号', 5.5), ('八号', 5),
                    ]
                    _fb_search_scope = original_instruction + '\n' + code_to_exec
                    for _cn_n, _cn_v in _fb_cn_sizes:
                        if re.search(re.escape(_cn_n), _fb_search_scope):
                            _fb_font_size = _cn_v
                            _fb_cn_matched = True
                            break
                    # 【修正】Pt(N) 仅在中文字号未命中时覆盖（用户明确说的中文字号优先级更高）
                    # 例如：指令说"小五号"但LLM代码写Pt(12)，应保留小五号=9磅
                    # 注意：不能用 == 9 判断（因为小五=9就是默认值），必须用标志位
                    if not _fb_cn_matched:
                        _fb_pt_m = re.search(r'Pt\s*\(\s*(\d+(?:\.\d+)?)\s*\)', code_to_exec)
                        if _fb_pt_m:
                            _fb_font_size = float(_fb_pt_m.group(1))

                    # 定位 doc=Document 行的缩进
                    _fb_doc_pos = re.search(
                        r'^(\s*)doc\s*=\s*Document\s*\(', code_to_exec, re.MULTILINE
                    )
                    if _fb_doc_pos:
                        _fb_indent = _fb_doc_pos.group(1)
                        _fb_start_p = _fb_doc_pos.start()

                        # 【关键】检测 doc=Document 是否被包裹在函数定义内
                        # 如果是，需要把引擎调用放到模块顶层（而非函数体内）
                        _fb_def_wrapper = None
                        _fb_code_before_raw = code_to_exec[:_fb_start_p]
                        _fb_def_lines = _fb_code_before_raw.split('\n')
                        for _dl in reversed(_fb_def_lines):
                            _dm = re.match(r'^(\s*)def\s+(\w+)\s*\(', _dl)
                            if _dm and len(_dm.group(1)) < len(_fb_indent):
                                _fb_def_wrapper = _dm.group(2)
                                _fb_def_start_line_idx = _fb_def_lines.index(_dl)
                                break

                        if _fb_def_wrapper:
                            # 函数包装场景：从 def 行开始切割，引擎调用放顶层
                            logger.info(
                                f"修正8k2-兜底: 检测到函数包装({_fb_def_wrapper})，"
                                f"将引擎调用提升到模块顶层"
                            )
                            _fb_code_before = '\n'.join(_fb_def_lines[:_fb_def_start_line_idx]).rstrip('\n')
                            # 关键修复：重置缩进为空，确保引擎调用在模块顶层（无缩进）
                            _fb_indent = ""
                        else:
                            _fb_code_before = _fb_code_before_raw.rstrip('\n')

                        # 找到 doc.save 或函数调用结束位置
                        _fb_after_block = code_to_exec[_fb_start_p:]
                        _fb_save_m = re.search(r'doc\.save\s*\([^)]+\)', _fb_after_block)
                        if _fb_save_m:
                            _fb_after_save = _fb_after_block[_fb_save_m.end():]
                        else:
                            # 无 save：尝试匹配函数定义结束（同缩进的非空非注释行）
                            _fb_after_save = ""

                        # 保留有意义的后续调用（非doc相关）
                        _fb_remaining = []
                        for _al in _fb_after_save.split('\n'):
                            _als = _al.strip()
                            if not _als or _als.startswith('#'):
                                continue
                            # 【关键】def wrapper场景：过滤掉对已替换函数的孤儿调用
                            if _fb_def_wrapper:
                                _fb_orphan_call_m = re.match(
                                    r'^' + re.escape(_fb_def_wrapper) + r'\s*\(', _als
                                )
                                if _fb_orphan_call_m:
                                    logger.info(
                                        f"修正8k2-兜底: 过滤掉对已替换函数 "
                                        f"'{_fb_def_wrapper}'的孤儿调用"
                                    )
                                    continue
                            if (re.match(r'(?:\w+\s*=)?\s*\w+\s*\(', _als)
                                    and 'Document' not in _als and 'doc.' not in _als):
                                _fb_remaining.append(_al)
                                continue
                            # 字面量/数字赋值 + 点号常量(WD_NUMBERING_TYPE.ROMAN 等)
                            if (re.match(r'\w+\s*=\s*[\'"]', _als)
                                    or re.match(r'\w+\s*=\s*\d+', _als)
                                    or re.match(r'\w+\s*=\s*\w+\.\w+', _als)):
                                _fb_remaining.append(_al)
                                continue
                            break

                        # 构建 set_page_numbers 调用（使用 word_engine.set_page_numbers 方法）
                        # 映射：number_format(roman/arabic), font_name, font_size_pt, alignment, section_index
                        _fb_num_fmt = "roman" if _fb_use_roman else "arabic"
                        # 【v5】传递 target_region 精准定位参数（与主分支C一致）
                        _fb_extra_pn = [
                            f"{_fb_indent}    number_format=\"{_fb_num_fmt}\",",
                            f"{_fb_indent}    font_name=\"{_fb_font_name}\",",
                            f"{_fb_indent}    font_size_pt={_fb_font_size},",
                        ]

                        # 指定目标区域（精准定位，不动其他区域）
                        if _fb_target_region:
                            _fb_extra_pn.append(
                                f"{_fb_indent}    target_region=\"{_fb_target_region}\","
                            )
                            logger.info(
                                f"修正8k2-兜底: 传递 target_region=\"{_fb_target_region}\""
                            )

                        # 【v4】纯阿拉伯目标模式 → 指定 section_index（优先级低于 target_region）
                        if not _fb_target_region and _fb_is_arabic_only_target and _fb_arabic_target_idx >= 0:
                            _fb_extra_pn.append(
                                f"{_fb_indent}    section_index={_fb_arabic_target_idx + 1},"
                            )

                        _fb_call_lines = [
                            f"{_fb_indent}word_engine = WordEngine()",
                            f"{_fb_indent}status, result_path, msg = word_engine.set_page_numbers(",
                            f"{_fb_indent}    \"{_fb_fp}\",",
                            *_fb_extra_pn,
                            f"{_fb_indent})",
                            f"{_fb_indent}if status == \"success\":",
                            f"{_fb_indent}    print(f\"页码格式设置完成: {{result_path}}\")",
                            f"{_fb_indent}else:",
                            f"{_fb_indent}    print(f\"失败: {{msg}}\")"
                        ]

                        _fb_all = _fb_call_lines
                        if _fb_remaining:
                            _fb_all.extend(_fb_remaining)

                        code_to_exec = _fb_code_before + '\n' + '\n'.join(_fb_all) + '\n'
                        _fallback_pn_triggered = True
                        logger.info(
                            f"修正8k2-兜底: 已重定向到 set_page_numbers("
                            f"number_format={_fb_num_fmt}, font_name={_fb_font_name}, "
                            f"font_size_pt={_fb_font_size}"
                            + (f", target_region=\"{_fb_target_region}\"" if _fb_target_region else "")
                            + (f", section_index={_fb_arabic_target_idx + 1}" if (not _fb_target_region) and _fb_is_arabic_only_target and _fb_arabic_target_idx >= 0 else "")
                            + ")"
                        )

    # 修正8k3: Word目录生成裸代码重定向到 engine.generate_toc()
    # 问题：模型用 doc.add_paragraph() 在文档末尾追加硬编码的假目录项，
    #       没有使用 WordEngine.generate_toc()，导致：
    #       a) 目录位置错误（末尾而非开头）
    #       b) 目录内容编造（硬编码列表而非从文档Heading提取）
    # 检测条件（多条件AND）：
    #   1. doc = Document(path) 存在
    #   2. 存在文档操作调用（LLM可能用 add_paragraph/add_table/add_heading 等编造目录）
    #   3. 代码或指令中包含 toc/目录 相关关键词
    has_doc_8k3 = bool(re.search(r'\bdoc\s*=\s*Document\s*\(', code_to_exec))
    # 【关键防护1】代码中已正确使用 generate_toc 引擎方法，则跳过本修正，避免误覆盖
    _already_has_generate_toc = bool(re.search(r'\bgenerate_toc\s*\(', code_to_exec))
    # 【精准检测】只有明确是"编造目录内容"的代码才触发：
    # - TOC/Table of Contents 样式名使用
    # - 遍历标题段落来手动构造目录列表（para.style.name.startswith("Heading")）
    # - 硬编码 Table of Contents 字符串
    # 注意：去掉了 add_paragraph/add_table/add_heading/doc.paragraphs 这些太宽泛的模式，
    #       避免误匹配其他非目录操作（如页码、格式修改等）
    _fake_toc_indicators = [
        r"\.style\s*=\s*['\"](?:Table of Contents|TOC \d)['\"]",
        r"para\.style\.name\.startswith\(['\"]Heading['\"]",
        r"['\"]Table of Contents['\"]",
        r'\btoc_paragraph\b',
        r'\btoc_item\b',
        r'\btoc_entry\b',
    ]
    has_doc_op_8k3 = any(
        bool(re.search(pat, code_to_exec)) for pat in _fake_toc_indicators
    )
    # 【精准意图检测】指令中需要明确有"生成目录"意图（不只是含"目录"二字）
    # 避免"在目录页添加页码"这类指令误触发目录生成修正
    _toc_intent_patterns = [
        r'(?:生成|插入|添加|创建|制作|建立)[^。\n，,]{0,10}目录',
        r'目录[^。\n，,]{0,10}(?:生成|插入|添加|创建|制作)',
        r'(?:generate|create|insert|add)\s*(?:toc|table\s*of\s*contents)',
        r'toc\s*=',
    ]
    _toc_search_scope = code_to_exec
    if original_instruction:
        _toc_search_scope = _toc_search_scope + '\n' + original_instruction
    has_toc_keyword_8k3 = any(
        bool(re.search(p, _toc_search_scope, re.IGNORECASE))
        for p in _toc_intent_patterns
    )

    if (has_doc_8k3 and not _already_has_generate_toc
            and has_doc_op_8k3 and has_toc_keyword_8k3):
        logger.info("修正8k3: 检测到目录生成裸代码模式，准备重定向到 generate_toc()")
        # 提取文件路径（三级回退）
        fp = None
        path_m = re.search(r'Document\s*\(\s*([r]?["\']([^"\']+)["\'])', code_to_exec)
        if path_m:
            fp = path_m.group(2).replace('\\', '/')
        else:
            var_m = re.search(r'doc\s*=\s*Document\s*\((\w+)\)', code_to_exec)
            if var_m:
                vname = var_m.group(1)
                vdef_m = re.search(re.escape(vname) + r'\s*=\s*[r]?["\']([^"\']+)["\']', code_to_exec)
                if vdef_m:
                    fp = vdef_m.group(1).replace('\\', '/')
                else:
                    param_m = re.search(
                        r'def\s+\w+\s*\([^)]*' + re.escape(vname) + r'[^)]*\)\s*:',
                        code_to_exec
                    )
                    if param_m:
                        fdef_m = re.search(r'def\s+(\w+)\s*\(', code_to_exec)
                        if fdef_m:
                            fname = fdef_m.group(1)
                            call_pat = (
                                r'(?:^|\n)(?!\s*def\b)' + re.escape(fname) +
                                r'\s*\(([^)]*)\)'
                            )
                            call_m = re.search(call_pat, code_to_exec, re.MULTILINE)
                            if call_m:
                                al = re.findall(
                                    r'[r]?(?:"([^"]*)"|\'([^\']*)\')',
                                    call_m.group(1))
                                fa = [a or b for a, b in al]
                                if fa:
                                    fp = fa[0].replace('\\', '/')

        if not fp:
            logger.warning("修正8k3: 无法提取文件路径，跳过目录生成重定向")
        else:
            # 提取toc_title和max_level（同时从代码和用户指令中搜索）
            _toc_scope_8k3 = code_to_exec
            if original_instruction:
                _toc_scope_8k3 = _toc_scope_8k3 + '\n' + original_instruction

            toc_title_match = re.search(
                r'(?:toc_title|目录标题)\s*=\s*(?:"|\')(.*?)(?:"|\')',
                _toc_scope_8k3, re.IGNORECASE)
            toc_title_val = toc_title_match.group(1) if toc_title_match else "目录"

            max_level_val = "3"
            # 优先从代码/指令中显式提取max_level
            ml_match = re.search(
                r'max_level\s*=\s*(\d+)', _toc_scope_8k3, re.IGNORECASE)
            if ml_match:
                max_level_val = ml_match.group(1)
            elif original_instruction:
                # 从指令中的"X级"/"N级目录"等表述推断
                _ml_num_m = re.search(r'(\d)\s*级(?:\s*目录)?', original_instruction)
                if _ml_num_m:
                    max_level_val = _ml_num_m.group(1)

            # 提取目录标题样式（字体/字号/加粗）
            _toc_font_name_8k3 = None
            _toc_font_size_8k3 = 16
            _toc_bold_8k3 = True
            if original_instruction:
                for _tfn in ['黑体', '宋体', '楷体', '仿宋', '微软雅黑']:
                    if re.search(re.escape(_tfn) + r'(?:.*?(?:目录|标题))?|目录.*?' + re.escape(_tfn),
                                 original_instruction, re.IGNORECASE):
                        _toc_font_name_8k3 = _tfn
                        break
                # 检测"不加粗"或"非加粗"
                if re.search(r'(?:不|非).*?(?:加粗|bold)', original_instruction, re.IGNORECASE):
                    _toc_bold_8k3 = False
                # 检测字号（如"二号"、"小二"等用于目录标题的）
                _toc_cn_sizes_8k3 = [('初号',42),('小初',36),('一号',26),('小一',24),
                                      ('二号',22),('小二',18),('三号',16),('小三',15),
                                      ('四号',14),('小四',12),('五号',10.5),('小五',9)]
                for _tcns, _tcnv in _toc_cn_sizes_8k3:
                    # 只匹配"目录标题+字号"或"字号+目录标题"
                    if re.search(r'(?:(?:目录|目 录)\s*(?:标题)?[^0-9]*' +
                                 re.escape(_tcns) + '|' +
                                 re.escape(_tcns) + r'.*?(?:目录|目 录))',
                                 original_instruction):
                        _toc_font_size_8k3 = _tcnv
                        break

            # 构建替换代码
            has_we = bool(re.search(r'\bword_engine\s*=\s*WordEngine\s*\(', code_to_exec))
            doc_pos_m = re.search(r'^(\s*)doc\s*=\s*Document\s*\(', code_to_exec, re.MULTILINE)
            if not doc_pos_m:
                logger.warning("修正8k3: 无法定位doc=Document位置，跳过")
            else:
                bi = doc_pos_m.group(1)

                # ===== 检测目录插入位置（文档开头 vs 内容开头）=====
                _toc_at_content_start = False
                if original_instruction:
                    _content_start_patterns = [
                        r'\u5185\u5bb9\u5f00\u5934',
                        r'(?:正文|内容|摘要)[^。\n]{0,5}\u5f00\u5934(?:\u751f)?(?:\u6210)?(?:\u76ee\u5f55)?',
                        r'\u5728[^。\n]{0,10}(?:\u6b63\u6587|\u5185\u5bb9|\u6458\u8981)[^。\n]{0,5}(?:\u4e4b\u540e|\u524d)\u751f\u6210',
                    ]
                    for _csp in _content_start_patterns:
                        try:
                            if re.search(_csp, original_instruction, re.IGNORECASE | re.DOTALL):
                                _toc_at_content_start = True
                                logger.info("修正8k3: \u68c0\u6d4b\u5230'\u5185\u5bb9\u5f00\u5934'\uff0cat_content_start=True")
                                break
                        except re.error:
                            pass

                # ===== 检测 def wrapper 场景（与 Branch D 一致）=====
                _toc_def_wrapper = None
                _toc_code_before_def = ""
                if doc_pos_m:
                    _toc_raw_before = code_to_exec[:doc_pos_m.start()]
                    for _tline in reversed(_toc_raw_before.split('\n')):
                        _tdm = re.match(r'^(\s*)def\s+(\w+)\s*\(', _tline)
                        if _tdm and len(_tdm.group(1)) < len(bi):
                            _toc_def_wrapper = _tdm.group(2)
                            _toc_code_before_def = _toc_raw_before.rstrip('\n')
                            break

                if _toc_def_wrapper:
                    # 函数包装场景：引擎调用提升到模块顶层（完整替换，不保留函数体）
                    logger.info(
                        f"修正8k3: 目录生成检测到函数包装({_toc_def_wrapper})，"
                        f"将引擎调用提升到模块顶层"
                    )
                    # 只提取 def 之前的、位于模块顶层的 import 和字面量赋值
                    # 【关键】必须排除带缩进的行——那些属于函数体内部，
                    #         直接拼接会导致缩进错位造成 SyntaxError
                    _toc_remaining_top_8k3 = []
                    for _bfr_line_toc in _toc_code_before_def.split('\n'):
                        _bfst_toc = _bfr_line_toc.strip()
                        if not _bfst_toc or _bfst_toc.startswith('#'):
                            continue
                        # 只保留零缩进的行（模块顶层语句）
                        if len(_bfr_line_toc) - len(_bfr_line_toc.lstrip()) > 0:
                            continue
                        if (_bfst_toc.startswith('import ') or
                                _bfst_toc.startswith('from ') or
                                re.match(r'\w+\s*=\s*[\'"]', _bfst_toc)):
                            _toc_remaining_top_8k3.append(_bfr_line_toc)

                    toc_call_lines = []
                    if not has_we:
                        toc_call_lines.append("word_engine = WordEngine()")
                    _toc_args_list_8k3 = [f'"{fp}"']
                    if toc_title_val != "\u76ee\u5f55":
                        _toc_args_list_8k3.append(f'toc_title="{toc_title_val}"')
                    if max_level_val != "3":
                        _toc_args_list_8k3.append(f'max_level={max_level_val}')
                    if _toc_font_name_8k3 and _toc_font_name_8k3 != "\u5fae\u8f6f\u96c5\u9ed1":
                        _toc_args_list_8k3.append(f'toc_font_name="{_toc_font_name_8k3}"')
                    if _toc_font_size_8k3 != 16:
                        _toc_args_list_8k3.append(f'toc_font_size_pt={_toc_font_size_8k3}')
                    if not _toc_bold_8k3:
                        _toc_args_list_8k3.append('toc_bold=False')
                    if _toc_at_content_start:
                        _toc_args_list_8k3.append('at_content_start=True')

                    toc_call_lines.extend([
                        "status, result_path, msg = word_engine.generate_toc(",
                        f"    {', '.join(_toc_args_list_8k3)}",
                        ")",
                        'if status == "success":',
                        '    print(f"\u76ee\u5f55\u5df2\u751f\u6210: {result_path}")',
                        'else:',
                        '    print(f"\u5931\u8d25: {msg}")',
                    ])
                    code_to_exec = '\n'.join(toc_call_lines + _toc_remaining_top_8k3) + '\n'
                else:
                    # 非def wrapper：标准替换流程
                    lines_before = []
                    if not has_we:
                        lines_before.append(bi + "word_engine = WordEngine()")

                    toc_args = [f'"{fp}"']
                    if toc_title_val != "\u76ee\u5f55":  # 非默认"目录"
                        toc_args.append(f'toc_title="{toc_title_val}"')
                    if max_level_val != "3":
                        toc_args.append(f'max_level={max_level_val}')
                    if _toc_font_name_8k3 and _toc_font_name_8k3 != "\u5fae\u8f6f\u96c5\u9ed1":
                        toc_args.append(f'toc_font_name="{_toc_font_name_8k3}"')
                    if _toc_font_size_8k3 != 16:
                        toc_args.append(f'toc_font_size_pt={_toc_font_size_8k3}')
                    if not _toc_bold_8k3:
                        toc_args.append('toc_bold=False')
                    if _toc_at_content_start:
                        toc_args.append('at_content_start=True')

                    toc_lines = [
                        f"{bi}status, result_path, msg = word_engine.generate_toc(",
                        f"{bi}    {', '.join(toc_args)}",
                        f"{bi})",
                        f"{bi}if status == \"success\":",
                        f"{bi}    print(f\"\u76ee\u5f55\u5df2\u751f\u6210: {{result_path}}\")",
                        f"{bi}else:",
                        f"{bi}    print(f\"\u5931\u8d25: {{msg}}\")"
                    ]

                    start_p = doc_pos_m.start()
                    code_bef = code_to_exec[:start_p].rstrip('\n')
                    after_block = code_to_exec[start_p:]
                    save_m = re.search(r'doc\.save\s*\([^)]+\)', after_block)

                    remaining = []
                    if save_m:
                        after_save_text = after_block[save_m.end():]
                        for al in after_save_text.split('\n'):
                            als = al.strip()
                            if not als or als.startswith('#'):
                                remaining.append(al)
                                continue
                            if re.match(r'(?:\w+\s*\(|\w+\s*=)', als):
                                remaining.append(al)
                                continue
                            break

                    all_new = lines_before + toc_lines
                    if remaining:
                        all_new.extend(remaining)

                    code_to_exec = code_bef + '\n' + '\n'.join(all_new) + '\n'

                logger.info(f"修正8k3: 目录生成已重定向到 generate_toc(title={toc_title_val}, level={max_level_val})")

    # 修正8k5: Word页码设置裸代码重定向到 engine.set_page_numbers()
    # 问题：模型生成的页码代码（footer.add_paragraph + font设置）被修正8k误判为格式修改
    #       导致页码功能完全丢失，只执行了 batch_modify_format
    # 检测条件（多条件AND，必须在修正8k之前运行以抢占优先权）：
    #   1. 存在 footer/page_number/页码 相关操作
    #   2. 原始指令包含页码相关关键词
    has_page_num_8k5 = bool(re.search(
        r'(?:footer|Footer)\.(?:page_numbers|add_paragraph)|'
        r'(?:PageNumber|page_number|页码|编页码)',
        code_to_exec))
    has_page_num_keyword_8k5 = bool(re.search(
        r'页码|罗马数字|arabic|roman|\bI\s+II\s+III\b',
        original_instruction or ''))
    has_doc_8k5 = bool(re.search(r'\bdoc\s*=\s*Document\s*\(', code_to_exec))

    if has_page_num_8k5 and has_page_num_keyword_8k5 and has_doc_8k5:
        logger.info("修正8k5: 检测到页码设置裸代码模式，准备重定向到 set_page_numbers()")
        _pn_fp = None
        _pn_path_m = re.search(r'Document\s*\(\s*([r]?["\']([^"\']+)["\'])', code_to_exec)
        if _pn_path_m:
            _pn_fp = _pn_path_m.group(2).replace('\\', '/')

        if not _pn_fp:
            logger.warning("修正8k5: 无法提取文件路径，跳过页码设置重定向")
        else:
            _pn_format = "roman"
            if re.search(r'arabic|\u963f\u62c9\u4f2f|\d+\s*\d+\s*\d+', original_instruction or ''):
                _pn_format = "arabic"
            elif re.search(r'roman|\u7f57\u9a6c|\b[Ii]\s+[Ii][Ii]\s+[Ii][Ii]\b', original_instruction or ''):
                _pn_format = "roman"

            _pn_font = "Times New Roman"
            _pn_font_m = re.search(
                r'font\.name\s*=\s*["\']([^"\']+)["\']', code_to_exec)
            if _pn_font_m:
                _pn_font = _pn_font_m.group(1)

            _pn_size_str = "9"
            _pn_size_m = re.search(r'Pt\s*\(\s*(\d+(?:\.\d+)?)\s*\)', code_to_exec)
            if _pn_size_m:
                _pn_size_str = _pn_size_m.group(1)

            _cn_sizes_pn = {
                '\u5c0f\u4e94': '9', '\u4e94': '10.5',
                '\u5c0f\u56db': '12', '\u56db': '14', '\u5c0c\u4e09': '16'}
            if original_instruction:
                for _cs_k, _cs_v in _cn_sizes_pn.items():
                    if _cs_k in original_instruction:
                        _pn_size_str = _cs_v
                        break

            _pn_align = "CENTER"
            if re.search(r'\u5de6\u5bf9\u9f50|left', original_instruction or '', re.I):
                _pn_align = "LEFT"
            elif re.search(r'\u53f3\u5bf9\u9f50|right', original_instruction or '', re.I):
                _pn_align = "RIGHT"

            _has_we_pn = bool(re.search(r'word_engine\s*=', code_to_exec))
            _pn_call = (
                f'status, result, msg = word_engine.set_page_numbers(\n'
                f'    "{_pn_fp}",\n'
                f'    number_format="{_pn_format}",\n'
                f'    font_name="{_pn_font}",\n'
                f'    font_size_pt={_pn_size_str},\n'
                f'    alignment="{_pn_align}")\n'
                f'if status == "success":\n'
                f'    print(f"\u9875\u7801\u8bbe\u7f6e\u5b8c\u6210: {{result}}")\n'
                f'else:\n'
                f'    print(f"\u5931\u8d25: {{msg}}")')

            _pn_doc_pos_m = re.search(r'^(\s*)doc\s*=\s*Document\s*\(', code_to_exec, re.MULTILINE)
            if _pn_doc_pos_m:
                _pn_bi = _pn_doc_pos_m.group(1)
                _pn_code_before = ''
                for _pl in code_to_exec.split('\n')[:code_to_exec.split('\n').index(_pn_doc_pos_m.group(0))]:
                    if _pl.strip() and not _pl.strip().startswith('#'):
                        if ('import ' in _pl or 'from ' in _pl
                                or re.match(r'\w+\s*=\s*[\'"]', _pl)):
                            _pn_code_before += _pl + '\n'

                _pn_new_lines = []
                if not _has_we_pn:
                    _pn_new_lines.append('word_engine = WordEngine()')
                _pn_new_lines.append(_pn_call)
                code_to_exec = _pn_code_before + '\n'.join(_pn_new_lines) + '\n'
                logger.info(
                    f"修正8k5: 页码设置已重定向到 set_page_numbers("
                    f"format={_pn_format}, font={_pn_font}, size={_pn_size_str}, align={_pn_align})")

    # 修正8k4: Word页边距裸代码重定向到 engine.set_page_margins()
    # 问题：模型用 doc.sections + Inches() 直接操作页边距，
    #       但修正-1/6 可能移除了 from docx.shared import Inches 导致 NameError
    # 检测条件（多条件AND）：
    #   1. doc = Document(path) 存在
    #   2. 存在 section.xxx_margin 赋值（top/bottom/left/right_margin）
    #   3. 函数名或注释中包含 margin/边距 相关关键词
    has_doc_8k4 = bool(re.search(r'\bdoc\s*=\s*Document\s*\(', code_to_exec))
    has_margin_assign_8k4 = bool(re.search(
        r'section\.(?:top|bottom|left|right)_margin\s*=',
        code_to_exec
    ))
    has_margin_keyword_8k4 = bool(re.search(
        r'(?:margin|边距|page.*margin)', code_to_exec, re.IGNORECASE))

    if (has_doc_8k4 and has_margin_assign_8k4 and has_margin_keyword_8k4):
        logger.info("修正8k4: 检测到页边距设置裸代码模式，准备重定向到 set_page_margins()")
        # 提取文件路径（三级回退，复用与8k3相同的逻辑）
        fp = None
        path_m = re.search(r'Document\s*\(\s*([r]?["\']([^"\']+)["\'])', code_to_exec)
        if path_m:
            fp = path_m.group(2).replace('\\', '/')
        else:
            var_m = re.search(r'doc\s*=\s*Document\s*\((\w+)\)', code_to_exec)
            if var_m:
                vname = var_m.group(1)
                vdef_m = re.search(
                    re.escape(vname) + r'\s*=\s*[r]?["\']([^"\']+)["\']',
                    code_to_exec
                )
                if vdef_m:
                    fp = vdef_m.group(1).replace('\\', '/')
                else:
                    param_m = re.search(
                        r'def\s+\w+\s*\([^)]*' + re.escape(vname) + r'[^)]*\)\s*:',
                        code_to_exec
                    )
                    if param_m:
                        fdef_m = re.search(r'def\s+(\w+)\s*\(', code_to_exec)
                        if fdef_m:
                            fname = fdef_m.group(1)
                            call_pat = (
                                r'(?:^|\n)(?!\s*def\b)' +
                                re.escape(fname) + r'\s*\(([^)]*)\)'
                            )
                            call_m = re.search(call_pat, code_to_exec, re.MULTILINE)
                            if call_m:
                                al = re.findall(
                                    r'[r]?(?:"([^"]*)"|\'([^\']*)\')',
                                    call_m.group(1)
                                )
                                fa = [a or b for a, b in al]
                                if fa:
                                    fp = fa[0].replace('\\', '/')

        if not fp:
            logger.warning("修正8k4: 无法提取文件路径，跳过页边距设置重定向")
        else:
            # 提取页边距参数值（从函数参数默认值或代码中提取）
            top_val = "2.54"
            bottom_val = "2.54"
            left_val = "3.17"
            right_val = "3.17"

            # 策略1：尝试从函数签名中的默认参数提取
            func_sig_m = re.search(
                r'def\s+\w+\s*\([^)]*(top_cm|top)\s*=\s*([\d.]+)',
                code_to_exec, re.IGNORECASE
            )
            if func_sig_m:
                top_val = func_sig_m.group(2)

            bottom_m = re.search(
                r'(?:bottom_cm|bottom)\s*=\s*([\d.]+)',
                code_to_exec, re.IGNORECASE
            )
            if bottom_m:
                bottom_val = bottom_m.group(1)

            left_m = re.search(
                r'(?:left_cm|left)\s*=\s*([\d.]+)',
                code_to_exec, re.IGNORECASE
            )
            if left_m:
                left_val = left_m.group(1)

            right_m = re.search(
                r'(?:right_cm|right)\s*=\s*([\d.]+)',
                code_to_exec, re.IGNORECASE
            )
            if right_m:
                right_val = right_m.group(1)

            # 构建替换代码
            has_we = bool(re.search(r'\bword_engine\s*=\s*WordEngine\s*\(', code_to_exec))
            doc_pos_m = re.search(r'^(\s*)doc\s*=\s*Document\s*\(', code_to_exec, re.MULTILINE)
            if not doc_pos_m:
                logger.warning("修正8k4: 无法定位doc=Document位置，跳过")
            else:
                bi = doc_pos_m.group(1)
                lines_before = []
                if not has_we:
                    lines_before.append(bi + "word_engine = WordEngine()")

                margin_lines = [
                    f"{bi}status, result_path, msg = word_engine.set_page_margins(",
                    f'{bi}    "{fp}",',
                    f"{bi}    top={top_val}, bottom={bottom_val},",
                    f"{bi}    left={left_val}, right={right_val}",
                    f"{bi})",
                    f"{bi}if status == \"success\":",
                    f'{bi}    print(f"页边距已设置: {{result_path}}")',
                    f"{bi}else:",
                    f'{bi}    print(f"失败: {{msg}}")'
                ]

                start_p = doc_pos_m.start()
                code_bef = code_to_exec[:start_p].rstrip('\n')
                after_block = code_to_exec[start_p:]
                save_m = re.search(r'doc\.save\s*\([^)]+\)', after_block)

                # 提取 doc.save 之后的剩余代码（函数调用等）
                # 注意：必须保留赋值+调用链（如 doc_path="xxx"; func(doc_path)）
                remaining = []
                if save_m:
                    after_save_text = after_block[save_m.end():]
                    # 只在遇到下一个 def / class / 彻底空区域时停止
                    for al in after_save_text.split('\n'):
                        als = al.strip()
                        if not als or als.startswith('#'):
                            # 空行和注释始终保留格式
                            remaining.append(al)
                            continue
                        # 函数调用、赋值语句都属于"剩余代码"
                        if re.match(r'(?:\w+\s*\(|\w+\s*=)', als):
                            remaining.append(al)
                            continue
                        # 其他内容（如 else/except 等）不属于剩余代码，停止
                        break

                all_new = lines_before + margin_lines
                if remaining:
                    all_new.extend(remaining)

                code_to_exec = code_bef + '\n' + '\n'.join(all_new) + '\n'
                logger.info(
                    f"修正8k4: 页边距已重定向到 set_page_margins("
                    f"top={top_val}, bottom={bottom_val}, "
                    f"left={left_val}, right={right_val})"
                )

    # 修正8l: 修复错误的 Document 对象访问
    # 问题：模型认为 read_word 返回 Document 对象，尝试访问 doc.paragraphs/doc.content
    # 实际：read_word 返回 (status, content_string, msg)，content 是纯文本字符串
    # 修正策略：
    #   1. 重写 for para in doc.xxx → for para in content.split('\n')
    #   2. 循环体内的 para.text/para.style 等 → para（因为 split 返回的是字符串）
    #   3. 如果模型直接用 doc = Document(path) 而非 WordEngine.read_word()，
    #      自动转换为 status, content, msg = word_engine.read_word(path)
    doc_for_pattern = re.compile(
        r'^(\s*)for\s+(\w+)\s+in\s+doc\.(paragraphs|content)\s*:\s*$',
        re.MULTILINE
    )

    if doc_for_pattern.search(code_to_exec):
        # 【写操作守卫】如果代码中包含 Document 写操作（如 .save()/.add_run() 等），
        # 说明模型意图是修改文档而非仅读取，此时不能将 doc=Document 转为 read_word（只读），
        # 否则会导致 doc 未定义或运行时错误。直接跳过修正8l，让后续规则（如8k2）处理。
        _write_patterns = [
            r'\.save\s*\(',              # doc.save()
            r'\.add_run\s*\(',           # para.add_run()
            r'\.add_paragraph\s*\(',     # doc.add_paragraph()
            r'\.add_heading\s*\(',       # doc.add_heading()
            r'\.add_table\s*\(',         # doc.add_table()
            r'\.add_picture\s*\(',       # doc.add_picture()
            r'\.insert_paragraph_before',# para.insert_paragraph_before()
            r'\bdoc\b.*\.styles\s*[\[]', # doc.styles['...']
            r'\bdoc\b.*\.tables',        # doc.tables (表格写入场景)
        ]
        has_write_ops = any(re.search(p, code_to_exec) for p in _write_patterns)
        if has_write_ops:
            logger.info("修正8l: 检测到Document写操作(.save/.add_run等)，跳过read_word转换以避免doc未定义错误")

        # 检查代码中是否已有 content 变量赋值
        has_content_var = bool(re.search(
            r'(?:^|\n)[ \t]*(?:status,\s*)?content(?:\s*,\s*\w+)?\s*=',
            code_to_exec
        ))

        # 如果没有 content 变量，且模型用了 doc = Document(path)，自动转换
        if not has_content_var and not has_write_ops:
            # 匹配两种形式：doc = Document("path") 或 doc = Document(path_var)
            doc_assign_pattern = re.compile(
                r'^(\s*)doc\s*=\s*Document\s*\(\s*([r]?["\']([^"\']+)["\']|[\w_]+)\s*\)\s*$',
                re.MULTILINE
            )
            doc_assign_match = doc_assign_pattern.search(code_to_exec)
            if doc_assign_match:
                indent = doc_assign_match.group(1)
                path_arg = doc_assign_match.group(2).strip()

                # 如果是字符串字面量，提取路径；如果是变量，直接使用
                if path_arg.startswith(('r"', "r'", '"', "'")):
                    # 字符串字面量
                    file_path = doc_assign_match.group(3).replace('\\', '/')
                    path_expr = f'"{file_path}"'
                else:
                    # 变量引用，需要从代码中找到变量定义
                    var_def_match = re.search(
                        rf'^[ \t]*{re.escape(path_arg)}\s*=\s*[r]?["\']([^"\']+)["\']',
                        code_to_exec, re.MULTILINE
                    )
                    if var_def_match:
                        file_path = var_def_match.group(1).replace('\\', '/')
                        path_expr = f'"{file_path}"'
                    else:
                        # 找不到变量定义，直接使用变量名
                        path_expr = path_arg

                # 替换 doc = Document(path) → status, content, msg = word_engine.read_word(path)
                old_line = doc_assign_match.group(0)
                new_lines = []
                # 检查代码中是否已有 word_engine 实例化
                has_word_engine = bool(re.search(r'\bword_engine\s*=\s*WordEngine\s*\(', code_to_exec))
                if not has_word_engine:
                    new_lines.append(f"{indent}word_engine = WordEngine()")
                new_lines.extend([
                    f"{indent}status, content, msg = word_engine.read_word({path_expr})",
                    f"{indent}if status != \"success\":",
                    f"{indent}    print(f\"读取失败: {{msg}}\")",
                    f"{indent}    content = ''  # 失败时设置空字符串避免后续错误"
                ])
                code_to_exec = code_to_exec.replace(old_line, '\n'.join(new_lines))
                logger.info(f"修正8l: 将 doc = Document(path) 转换为 word_engine.read_word() 并自动创建 content 变量")

    # 阶段2: 循环重写（仅在非写操作场景下执行，否则 content 变量不存在）
    _write_patterns_8l_phase2 = [
        r'\.save\s*\(',
        r'\.add_run\s*\(',
        r'\.add_paragraph\s*\(',
        r'\.add_heading\s*\(',
        r'\bdoc\b.*\.styles\s*[\[]',
    ]
    _has_write_in_loop_block = any(re.search(p, code_to_exec) for p in _write_patterns_8l_phase2)

    if doc_for_pattern.search(code_to_exec) and not _has_write_in_loop_block:
        lines = code_to_exec.split('\n')
        new_lines = []
        loop_var = None
        in_doc_loop = False
        loop_indent = 0

        for i, line in enumerate(lines):
            stripped = line.strip()
            current_indent = len(line) - len(line.lstrip())

            if in_doc_loop:
                if not stripped:
                    new_lines.append(line)
                    continue
                if current_indent <= loop_indent:
                    in_doc_loop = False
                    new_lines.append(line)
                    continue

                # 循环体内：para.text/para.style/para.xxx → para（字符串没有 .text 属性）
                if loop_var:
                    # 移除对 loop_var 的 Document 对象属性访问
                    modified = re.sub(
                        rf'\b{loop_var}\.(text|style|paragraph_format|runs|text_format)\b',
                        loop_var, line
                    )
                    # 也处理 strip()：字符串有 strip()，保持不变
                    if modified != line:
                        logger.info(f"修正8l: 循环体内 Document 属性访问已修正: {stripped}")
                    new_lines.append(modified)
                else:
                    new_lines.append(line)
                continue

            match = doc_for_pattern.match(line)
            if match:
                in_doc_loop = True
                loop_indent = current_indent
                loop_var = match.group(2)  # 如 "para", "p"
                doc_attr = match.group(3)   # "paragraphs" or "content"
                # 重写 for 循环：content 是纯文本，按行遍历
                new_line = f"{line[:loop_indent]}for {loop_var} in content.split('\\n'):"
                logger.info(f"修正8l: 重写 Document 对象遍历循环: for {loop_var} in doc.{doc_attr} → for {loop_var} in content.split('\\n')")
                new_lines.append(new_line)
            elif re.search(r'\bdoc\.(paragraphs|content)\b', line):
                # 单独的 doc.paragraphs/doc.content 访问（非 for 循环）
                logger.info(f"修正8l: 移除错误的 Document 属性访问: {stripped}")
            else:
                new_lines.append(line)

        code_to_exec = '\n'.join(new_lines)
        logger.info("修正8l: 已将 Document 对象遍历重写为纯文本遍历")

    # 修正8l-extra: 检测并修复错误的split逻辑（提取表格数据时的常见错误）
    # 问题：模型用 para.split('待办事项：')[1] 这种逻辑，假设每行都有分隔符，导致IndexError
    # 场景：提取Word表格数据时，数据行不包含表头关键词，split会失败
    # 修正：将危险的split索引访问改为安全的逻辑
    # 注意：此修正必须在修正8l的循环重写之后运行
    dangerous_split_pattern = re.compile(
        r'(\s+)if\s+["\']([^"\']+)["\']\s+in\s+(\w+)\s*:\s*\n'
        r'\1\s+(\w+)\.append\(\3\.split\(["\']([^"\']+)["\']\)\s*\[\s*(\d+)\s*\](?:\.strip\(\))?\s*\)',
        re.MULTILINE
    )

    matches = list(dangerous_split_pattern.finditer(code_to_exec))
    if matches:
        for match in reversed(matches):
            indent = match.group(1)
            keyword = match.group(2)
            var_name = match.group(3)
            list_name = match.group(4)
            separator = match.group(5)
            index = match.group(6)

            logger.warning(
                f"修正8l-extra: 检测到危险的split索引访问 .split('{separator}')[{index}]，将修复为安全逻辑"
            )

            # 替换为安全的逻辑：先split，检查长度，再访问
            safe_code = (
                f"{indent}if '{keyword}' in {var_name}:\n"
                f"{indent}    parts = {var_name}.split('{separator}')\n"
                f"{indent}    if len(parts) > {index}:\n"
                f"{indent}        {list_name}.append(parts[{index}].strip())\n"
            )

            old_code = match.group(0)
            code_to_exec = code_to_exec.replace(old_code, safe_code)
            logger.info(f"修正8l-extra: 已将危险的split逻辑替换为安全逻辑")

    # 修正8g: df.to_excel → engine.save_df_to_excel（智能选择保存模式）
    # 【2026-04-07】新增：检测用户是否明确指定输出路径
    # - 用户明确指定（包含"保存到"、"存入"、"导出为"等关键词）：新文件模式
    # - 用户未指定：原文件新sheet模式（force_new=False）
    if 'save_df_to_excel' not in code_to_exec:
        to_excel_match = re.search(r'(\w+)\.to_excel\s*\(', code_to_exec)
        if to_excel_match:
            # 检测用户是否明确指定输出路径
            output_keywords = ['保存到', '存入', '导出为', '输出到', '写入到', '另存为',
                             '保存至', '存至', '导出到', '输出为']
            user_specified_output = any(kw in original_instruction for kw in output_keywords) if original_instruction else False
            
            # 提取源文件路径（从 read_excel 或 pd.read_excel 调用中）
            source_file_path = None
            # 匹配 status, df, msg = engine.read_excel("path") 或 df = pd.read_excel("path")
            # 注意：path 变量可能在修正-1中已经被修改，所以需要匹配多种形式
            path_patterns = [
                r'status\s*,\s*\w+\s*,\s*\w+\s*=\s*\w+\.read_excel\s*\(\s*["\']([^"\']+)["\']',
                r'\w+\s*=\s*(?:pd\.)?read_excel\s*\(\s*["\']([^"\']+)["\']',
                r'file_path\s*=\s*[r]?["\']([^"\']+)["\']',
                r'path\s*=\s*[r]?["\']([^"\']+)["\']',  # 新增：匹配 path = "xxx"
            ]
            for pattern in path_patterns:
                path_m = re.search(pattern, code_to_exec)
                if path_m:
                    source_file_path = path_m.group(1).replace('\\', '/')
                    break
            
            if not user_specified_output and source_file_path:
                # 用户未指定输出路径 → 保存到原文件新sheet
                df_var = to_excel_match.group(1)
                # 提取 to_excel 的原始参数（输出路径等）
                to_excel_call_match = re.search(rf'{df_var}\.to_excel\s*\(([^)]+)\)', code_to_exec)
                if to_excel_call_match:
                    original_args = to_excel_call_match.group(1)
                    # 解析原始参数中的 index=False 等
                    has_index_false = 'index=False' in original_args or 'index = False' in original_args
                    # 构建新的 save_df_to_excel 调用
                    index_arg = ', index=False' if has_index_false else ''
                    code_to_exec = re.sub(
                        rf'{df_var}\.to_excel\s*\([^)]+\)',
                        f'excel_engine.save_df_to_excel({df_var}, "{source_file_path}", sheet_name="处理结果"{index_arg}, force_new=False)',
                        code_to_exec
                    )
                    # 删除无用的输出路径变量赋值（避免误导用户）
                    # 匹配 output_file_path = "xxx" 或 output_path = "xxx" 等
                    code_to_exec = re.sub(
                        r'^\s*(output_file_path|output_path|result_path|save_path)\s*=\s*[r]?["\'][^"\']+["\']\s*$',
                        f'# 结果已保存到原文件新sheet: {source_file_path} (工作表: 处理结果)',
                        code_to_exec,
                        flags=re.MULTILINE
                    )
                    
                    # 修复 print() 语句中对已删除变量的引用
                    # 匹配 print(f"...{output_file_path}") 或 print("...", output_file_path) 等
                    for var_name in ['output_file_path', 'output_path', 'result_path', 'save_path']:
                        # 匹配 print(f"...{var_name}...") 格式
                        code_to_exec = re.sub(
                            rf'(print\s*\(\s*f["\'][^"\']*?)\{{{var_name}\}}([^"\']*["\']\s*\))',
                            rf'\1{source_file_path} (工作表: 处理结果)\2',
                            code_to_exec
                        )
                        # 匹配 print("...", var_name) 格式
                        code_to_exec = re.sub(
                            rf'(print\s*\([^)]*?)\b{var_name}\b([^)]*\))',
                            rf'\1"{source_file_path} (工作表: 处理结果)"\2',
                            code_to_exec
                        )
                    
                    logger.info(f"修正8g: 用户未指定输出路径，改为保存到原文件新sheet (force_new=False)")
            else:
                # 用户明确指定输出路径 或 无法提取源文件路径 → 保持原转换逻辑
                code_to_exec = re.sub(
                    r'(\w+)\.to_excel\s*\(([^)]+)\)',
                    r'excel_engine.save_df_to_excel(\1, \2)',
                    code_to_exec
                )
                if user_specified_output:
                    logger.info(f"修正8g: 用户明确指定输出路径，使用新文件模式")
                else:
                    logger.info(f"修正8g: 无法提取源文件路径，使用原转换逻辑")
            
            # 如果代码中没有 excel_engine 实例化，自动注入
            if not re.search(r'\bexcel_engine\s*=\s*ExcelEngine\s*\(', code_to_exec):
                # 尝试在 word_engine = WordEngine() 后面插入
                wm_match = re.search(r'^([ \t]*)word_engine\s*=\s*WordEngine\(\)\s*\n', code_to_exec, re.MULTILINE)
                if wm_match:
                    indent = wm_match.group(1)
                    insert_pos = wm_match.end()
                    code_to_exec = (code_to_exec[:insert_pos] +
                                    f"{indent}excel_engine = ExcelEngine()\n" +
                                    code_to_exec[insert_pos:])
                else:
                    # 在第一行非注释非import代码前插入
                    lines = code_to_exec.split('\n')
                    for idx, line in enumerate(lines):
                        stripped = line.strip()
                        if stripped and not stripped.startswith('#') and not stripped.startswith('import'):
                            lines.insert(idx, 'excel_engine = ExcelEngine()')
                            break
                    code_to_exec = '\n'.join(lines)
                logger.info("修正8g: 自动注入 excel_engine = ExcelEngine() 实例")
    
    # 修正8g-2: 处理已存在的 save_df_to_excel 调用（智能选择输出模式）
    # 场景：模型直接生成了 save_df_to_excel，但用户未指定输出路径
    # 策略：检测 output_path 变量，如果用户未指定输出路径，改为保存到原文件新sheet
    # 【2026-04-07 21:40】新增修正
    elif 'save_df_to_excel' in code_to_exec:
        # 检测用户是否明确指定输出路径
        output_keywords = ['保存到', '存入', '导出为', '输出到', '写入到', '另存为',
                         '保存至', '存至', '导出到', '输出为']
        user_specified_output = any(kw in original_instruction for kw in output_keywords) if original_instruction else False
        
        if not user_specified_output:
            # 用户未指定输出路径 → 检查是否有 output_path 变量
            output_path_var_match = re.search(
                r'(output_file_path|output_path|result_path|save_path)\s*=\s*[r]?["\']([^"\']+)["\']',
                code_to_exec
            )
            
            if output_path_var_match:
                # 提取源文件路径
                source_file_path = None
                path_patterns = [
                    r'status\s*,\s*\w+\s*,\s*\w+\s*=\s*\w+\.read_excel\s*\(\s*["\']([^"\']+)["\']',
                    r'\w+\s*=\s*(?:pd\.)?read_excel\s*\(\s*["\']([^"\']+)["\']',
                    r'file_path\s*=\s*[r]?["\']([^"\']+)["\']',
                    r'path\s*=\s*[r]?["\']([^"\']+)["\']',
                ]
                for pattern in path_patterns:
                    path_m = re.search(pattern, code_to_exec)
                    if path_m:
                        source_file_path = path_m.group(1).replace('\\', '/')
                        break
                
                if source_file_path:
                    # 找到 save_df_to_excel 调用
                    save_call_match = re.search(
                        r'(\w+)\.save_df_to_excel\s*\(\s*(\w+)\s*,\s*(\w+)\s*([^)]*)\)',
                        code_to_exec
                    )
                    if save_call_match:
                        engine_var = save_call_match.group(1)
                        data_var = save_call_match.group(2)
                        path_var = save_call_match.group(3)
                        extra_args = save_call_match.group(4).strip()
                        
                        # 检查是否有 index=False 等参数
                        has_index_false = 'index=False' in extra_args or 'index = False' in extra_args
                        index_arg = ', index=False' if has_index_false else ''
                        
                        # 替换为保存到原文件新sheet
                        new_save_call = f'{engine_var}.save_df_to_excel({data_var}, "{source_file_path}", sheet_name="处理结果"{index_arg}, force_new=False)'
                        code_to_exec = code_to_exec.replace(save_call_match.group(0), new_save_call)
                        
                        # 删除输出路径变量赋值
                        code_to_exec = re.sub(
                            r'^\s*(output_file_path|output_path|result_path|save_path)\s*=\s*[r]?["\'][^"\']+["\']\s*$',
                            f'# 结果已保存到原文件新sheet: {source_file_path} (工作表: 处理结果)',
                            code_to_exec,
                            flags=re.MULTILINE
                        )
                        
                        # 修复 print 语句
                        for var_name in ['output_file_path', 'output_path', 'result_path', 'save_path']:
                            code_to_exec = re.sub(
                                rf'(print\s*\(\s*f["\'][^"\']*?)\{{{var_name}\}}([^"\']*["\']\s*\))',
                                rf'\1{source_file_path} (工作表: 处理结果)\2',
                                code_to_exec
                            )
                            code_to_exec = re.sub(
                                rf'(print\s*\([^)]*?)\b{var_name}\b([^)]*\))',
                                rf'\1"{source_file_path} (工作表: 处理结果)"\2',
                                code_to_exec
                            )
                        
                        logger.info(f"修正8g-2: 用户未指定输出路径，将 save_df_to_excel 改为保存到原文件新sheet (force_new=False)")

    # 修正8h: 修复 engine.status/error/message 伪属性
    code_to_exec = re.sub(r'\b\w*engine\.status\b', 'status', code_to_exec)
    code_to_exec = re.sub(r'\b\w*engine\.error\b', 'msg', code_to_exec)
    code_to_exec = re.sub(r'\b\w*engine\.message\b', 'msg', code_to_exec)

    # 修正8h-extra: 移除引擎对象上编造的伪方法调用
    code_to_exec = re.sub(r'\b(\w+)\s*=\s*\w*engine\.get_status\s*\(\s*\)', r'\1 = "success"', code_to_exec)
    code_to_exec = re.sub(r'\b(\w+)\s*=\s*\w*engine\.get_error\s*\(\s*\)', r'\1 = ""', code_to_exec)
    code_to_exec = re.sub(r'\b(\w+)\s*=\s*\w*engine\.get_message\s*\(\s*\)', r'\1 = msg', code_to_exec)
    code_to_exec = re.sub(r'\b(\w+)\s*=\s*\w*engine\.get_result\s*\(\s*\)', r'\1 = df', code_to_exec)
    code_to_exec = re.sub(r'^\s*\w*engine\.get_(status|error|message|result)\s*\(\s*\)\s*\n', '', code_to_exec, flags=re.MULTILINE)

    # 修正8i: filter_data 错误调用修正
    def fix_filter_data_calls(code):
        lines = code.split('\n')
        fixed_lines = []
        for line in lines:
            match = re.search(r'(\w+)\.filter_data\s*\(([^,]+),\s*([^,)]+)(?:,\s*([^)]+))?\)', line)
            if match:
                engine_var = match.group(1)
                path_arg = match.group(2)
                second_arg = match.group(3).strip()
                third_arg = match.group(4)
                
                if third_arg and re.match(r'["\']([^"\']+)["\']', second_arg):
                    cond_match = re.match(r'\s*["\']\s*(>=|<=|!=|>|<)\s*(\d+\.?\d*)\s*["\']\s*', third_arg)
                    if cond_match:
                        col_name = second_arg.strip('"\'')
                        op = cond_match.group(1)
                        num_val = cond_match.group(2)
                        fixed_line = re.sub(
                            r'\w+\.filter_data\s*\([^)]+\)',
                            f'{engine_var}.filter_data({path_arg}, {{"{col_name}": ("{op}", {num_val})}})',
                            line
                        )
                        fixed_lines.append(fixed_line)
                        logger.info(f"修正8i: filter_data(col, condition) 已修正为 filter_data(dict): {{{col_name}: ({op}, {num_val})}}")
                        continue
                
                if re.match(r'["\']\s*(>=|<=|!=|>|<)\s*(\d+)\s*["\']', second_arg):
                    fixed_line = line.replace(f'{engine_var}.filter_data', f'{engine_var}.filter_by_value')
                    fixed_lines.append(fixed_line)
                    logger.info(f"修正8i: filter_data 错误调用已修正为 filter_by_value ({second_arg})")
                    continue
            
            fixed_lines.append(line)
        return '\n'.join(fixed_lines)

    code_to_exec = fix_filter_data_calls(code_to_exec)

    # 修正8j: filter_by_value 非法关键字参数修正 + dict 位置参数转换
    def _parse_filter_conditions_from_dict(dict_str):
        """从 dict 字面量字符串中解析筛选条件，转为 filter_data 的格式。
        
        输入: 'KPI得分": "大于85"'（dict 的花括号内部内容）
        输出: list of condition strings, 如 ['"KPI得分": (">", 85)']
        """
        conditions = []
        for pair in dict_str.split(','):
            pair = pair.strip()
            if not pair:
                continue
            colon_idx = pair.find(':')
            if colon_idx == -1:
                continue
            col_name = pair[:colon_idx].strip().strip('"\'')
            col_val = pair[colon_idx+1:].strip().strip('"\'')

            comparison_map = {
                '>': '>', '>=': '>=', '<': '<', '<=': '<=', '!=': '!=',
                '大于': '>', '小于': '<', '大于等于': '>=', '小于等于': '<=',
                '等于': '=', '是': '=',
            }
            matched_op = None
            matched_num = None
            cn_op_re = re.match(r'^(大于等于|小于等于|不等于|大于|小于|等于|是)(-?\d+\.?\d*)\s*$', col_val)
            if cn_op_re:
                op_text = cn_op_re.group(1)
                num_str = cn_op_re.group(2)
                matched_op = comparison_map.get(op_text, '>')
                matched_num = int(num_str) if '.' not in num_str else float(num_str)
            else:
                sym_op_re = re.match(r'^(>=|<=|!=|>|<)\s*(-?\d+\.?\d*)\s*$', col_val)
                if sym_op_re:
                    matched_op = sym_op_re.group(1)
                    num_str = sym_op_re.group(2)
                    matched_num = int(num_str) if '.' not in num_str else float(num_str)

            if matched_op and matched_num is not None:
                actual_op = '=' if matched_op == '=' else matched_op
                conditions.append(f'"{col_name}": ("{actual_op}", {matched_num})')
            else:
                conditions.append(f'"{col_name}": "{col_val}"')
        return conditions

    def fix_filter_by_value_args(code):
        pattern = re.compile(r'(\w+\.filter_by_value\s*\()([^)]+)(\))')
        lines = code.split('\n')

        # ── 预扫描：收集 dict 变量定义（变量名 → dict 内部内容字符串）──
        # 场景：filter_criteria = {"KPI得分": "大于85"}
        #        engine.filter_by_value(path, filter_criteria)
        # 需要从 filter_criteria 向上找到 dict 定义
        dict_var_defs = {}
        for line in lines:
            assign_match = re.match(r'^\s*(\w+)\s*=\s*(\{[^}]+\})\s*$', line)
            if assign_match:
                var_name = assign_match.group(1)
                dict_literal = assign_match.group(2)
                dict_var_defs[var_name] = dict_literal

        fixed_lines = []
        for line in lines:
            match = pattern.search(line)
            if not match:
                fixed_lines.append(line)
                continue
            
            prefix = match.group(1)
            args_str = match.group(2)
            suffix = match.group(3)
            
            pos_args = []
            kwargs = {}
            has_value_kw = False
            
            current_arg = ''
            in_quote = False
            quote_char = None
            for ch in args_str:
                if ch in ('"', "'") and (not in_quote or ch == quote_char):
                    if in_quote:
                        in_quote = False
                        quote_char = None
                    else:
                        in_quote = True
                        quote_char = ch
                    current_arg += ch
                elif ch == ',' and not in_quote:
                    arg = current_arg.strip()
                    if '=' in arg and not arg.startswith('='):
                        key, val = arg.split('=', 1)
                        key = key.strip()
                        kwargs[key] = val.strip()
                    else:
                        pos_args.append(arg)
                    current_arg = ''
                else:
                    current_arg += ch
            if current_arg.strip():
                arg = current_arg.strip()
                if '=' in arg and not arg.startswith('='):
                    key, val = arg.split('=', 1)
                    key = key.strip()
                    kwargs[key] = val.strip()
                else:
                    pos_args.append(arg)
            
            illegal_keys = {'column', 'col', 'value', 'target', 'filter_value', 'condition', 'cond'}

            # ── 检测第二个位置参数是否为 dict ──
            # 场景1（内联）: filter_by_value(path, {"KPI得分": "大于85"})
            # 场景2（变量引用）: filter_criteria = {"KPI得分": "大于85"}
            #                      filter_by_value(path, filter_criteria)
            # dict 是 filter_data 的合法参数格式，但不是 filter_by_value 的合法参数
            if len(pos_args) >= 2:
                second_arg = pos_args[1].strip()
                dict_literal = None
                if second_arg.startswith('{') and second_arg.endswith('}'):
                    # 内联 dict 字面量
                    dict_literal = second_arg
                elif second_arg in dict_var_defs:
                    # 变量引用，查找其 dict 定义
                    dict_literal = dict_var_defs[second_arg]

                if dict_literal:
                    dict_content = dict_literal.strip('{}').strip()
                    if dict_content:
                        conditions = _parse_filter_conditions_from_dict(dict_content)
                        if conditions:
                            conditions_str = ', '.join(conditions)
                            # 用 filter_data 替换 filter_by_value（dict 是 filter_data 的合法参数）
                            data_prefix = prefix.replace('filter_by_value', 'filter_data')
                            new_call = f'{data_prefix}{pos_args[0]}, {{{conditions_str}}}{suffix}'
                            fixed_lines.append(re.sub(r'\w+\.filter_by_value\s*\([^)]+\)', new_call, line))
                            logger.info(f"修正8j: filter_by_value 的 dict 位置参数已转为 filter_data: {{{conditions_str}}}")
                            continue

            has_illegal = any(k in illegal_keys for k in kwargs)
            
            if not has_illegal:
                fixed_lines.append(line)
                continue
            
            new_args = list(pos_args)
            
            if 'value' in kwargs:
                new_args.append(kwargs['value'])
                has_value_kw = True
            elif 'target' in kwargs:
                new_args.append(kwargs['target'])
                has_value_kw = True
            elif 'filter_value' in kwargs:
                new_args.append(kwargs['filter_value'])
                has_value_kw = True
            elif 'condition' in kwargs:
                new_args.append(kwargs['condition'])
                has_value_kw = True
            elif 'cond' in kwargs:
                new_args.append(kwargs['cond'])
                has_value_kw = True
            
            if not has_value_kw and 'column' in kwargs:
                pass
            
            if 'sheet_name' in kwargs:
                new_args.append(f'sheet_name={kwargs["sheet_name"]}')
            if 'output_path' in kwargs:
                new_args.append(f'output_path={kwargs["output_path"]}')
            
            new_call = f'{prefix}{", ".join(new_args)}{suffix}'
            fixed_lines.append(re.sub(r'\w+\.filter_by_value\s*\([^)]+\)', new_call, line))
            logger.info(f"修正8j: filter_by_value 非法关键字参数已修正，移除非法参数: {set(illegal_keys) & set(kwargs.keys())}")
        
        return '\n'.join(fixed_lines)
    
    code_to_exec = fix_filter_by_value_args(code_to_exec)

    # 修正8k: filter_by_value SQL风格条件 + 多余位置参数修正
    # 问题1：模型传 SQL 风格条件字符串如 "产品名称 = '智能手机'"、'KPI得分 > 85'
    #   filter_by_value 的 target_value 参数期望的是实际值（如 "智能手机"），不是 SQL 表达式
    #   修正策略：解析 SQL 表达式，提取列名和值，转为 filter_data 调用
    # 问题2：模型传了第三个位置参数作为 sheet_name（如 "筛选结果"）
    #   filter_by_value 会自动将结果写入原文件新sheet，不需要也不接受工作表名参数
    #   修正策略：移除第三个位置参数
    def fix_filter_by_value_sql_condition(code):
        lines = code.split('\n')
        fixed_lines = []

        # 先收集代码中所有变量赋值，用于解析变量引用
        # 例如 filter_condition = "产品名称 = '智能手机'"
        var_assignments = {}
        for line in lines:
            m = re.match(r"""^\s*(\w+)\s*=\s*(.+)$""", line)
            if m:
                var_name = m.group(1)
                var_value = m.group(2).strip()
                var_assignments[var_name] = var_value

        for line in lines:
            stripped = line.strip()
            # 跳过注释行
            if stripped.startswith('#'):
                fixed_lines.append(line)
                continue

            # 查找 filter_by_value 调用
            fbv_match = re.search(r'(\w+)\.filter_by_value\s*\(', stripped)
            if not fbv_match:
                fixed_lines.append(line)
                continue

            engine_var = fbv_match.group(1)

            # 安全提取括号内的参数（处理嵌套引号）
            call_start = fbv_match.end()
            paren_depth = 1
            i = call_start
            args_content = ''
            while i < len(stripped) and paren_depth > 0:
                ch = stripped[i]
                if ch in ('"', "'"):
                    quote_char = ch
                    args_content += ch
                    i += 1
                    while i < len(stripped) and stripped[i] != quote_char:
                        args_content += stripped[i]
                        i += 1
                    if i < len(stripped):
                        args_content += stripped[i]
                        i += 1
                    continue
                elif ch == '(':
                    paren_depth += 1
                elif ch == ')':
                    paren_depth -= 1
                    if paren_depth == 0:
                        break
                args_content += ch
                i += 1

            args_str = args_content.strip()
            if not args_str:
                fixed_lines.append(line)
                continue

            # 手动分割参数
            raw_args = []
            current_arg = ''
            depth = 0
            in_q = False
            qc = None
            for ch in args_str:
                if ch in ('"', "'") and not in_q:
                    in_q = True
                    qc = ch
                    current_arg += ch
                elif ch == qc and in_q:
                    in_q = False
                    current_arg += ch
                elif not in_q:
                    if ch == '(':
                        depth += 1
                        current_arg += ch
                    elif ch == ')':
                        depth -= 1
                        current_arg += ch
                    elif ch == ',' and depth == 0:
                        raw_args.append(current_arg.strip())
                        current_arg = ''
                    else:
                        current_arg += ch
                else:
                    current_arg += ch
            if current_arg.strip():
                raw_args.append(current_arg.strip())

            if len(raw_args) < 2:
                fixed_lines.append(line)
                continue

            file_path_arg = raw_args[0]
            target_value_arg = raw_args[1]

            # 解析 target_value：可能是字符串字面量或变量引用
            # 先尝试字符串字面量
            tv_str_match = re.match(r"""^(['\"])(.+?)\1$""", target_value_arg.strip())
            if tv_str_match:
                target_value_str = tv_str_match.group(2)
            elif target_value_arg.strip() in var_assignments:
                # 变量引用 → 获取变量的字符串值
                ref_val = var_assignments[target_value_arg.strip()]
                ref_str_match = re.match(r"""^(['\"])(.+?)\1$""", ref_val.strip())
                target_value_str = ref_str_match.group(2) if ref_str_match else None
                # 用变量值替换变量引用（方便后续生成正确的 filter_data 调用）
                if target_value_str is not None:
                    target_value_arg = ref_val
            else:
                target_value_str = None

            # 检查第三个参数是否是工作表名
            has_extra_sheet_name = False
            if len(raw_args) >= 3:
                third_arg = raw_args[2].strip()
                # 第三个参数可能是字符串字面量或变量引用
                third_str = None
                ta_str_match = re.match(r"""^(['\"])(.+?)\1$""", third_arg)
                if ta_str_match:
                    third_str = ta_str_match.group(2)
                elif third_arg in var_assignments:
                    ref_val = var_assignments[third_arg]
                    ta_ref_match = re.match(r"""^(['\"])(.+?)\1$""", ref_val.strip())
                    if ta_ref_match:
                        third_str = ta_ref_match.group(2)
                if third_str:
                    sheet_name_hints = ['筛选', '结果', '新', '过滤', '导出', '输出']
                    if any(h in third_str for h in sheet_name_hints) or \
                       third_str.lower() in ['sheet', 'sheet1', 'result', 'filtered']:
                        has_extra_sheet_name = True

            # 检查 target_value 是否是 SQL 风格条件
            sql_value_match = None
            if target_value_str is not None:
                # 模式: "列名 = '值'" / "列名='值'" / "列名 = \"值\""
                sql_value_match = re.match(
                    r"""^(.+?)\s*(=|==|!=|>|<|>=|<=)\s*['"](.+?)['"]\s*$""",
                    target_value_str
                )

            sql_like_match = None
            if target_value_str is not None and not sql_value_match:
                # 模式: 'KPI得分 > 85' / "销售额 >= 1000000"
                sql_like_match = re.match(
                    r"""^(.+?)\s*(>=|<=|!=|>|<)\s*(-?\d+\.?\d*)\s*$""",
                    target_value_str
                )

            indent_match = re.match(r'^(\s*)', line)
            indent = indent_match.group(1) if indent_match else ''

            if sql_value_match:
                col_name = sql_value_match.group(1).strip().strip("'\"")
                op = sql_value_match.group(2)
                val = sql_value_match.group(3).strip()

                # "=" 转为精确匹配（filter_data 用 == 精确匹配处理字符串）
                new_line = f'{indent}status, result, msg = {engine_var}.filter_data({file_path_arg}, {{"{col_name}": "{val}"}})'
                fixed_lines.append(new_line)
                logger.info(f"修正8k: SQL条件 '{target_value_str}' 转为 filter_data(col='{col_name}', val='{val}')")
                continue
            elif sql_like_match:
                col_name = sql_like_match.group(1).strip().strip("'\"")
                op = sql_like_match.group(2)
                num_val = sql_like_match.group(3)

                new_line = f'{indent}status, result, msg = {engine_var}.filter_data({file_path_arg}, {{"{col_name}": ("{op}", {num_val})}})'
                fixed_lines.append(new_line)
                logger.info(f"修正8k: SQL条件 '{target_value_str}' 转为 filter_data(col='{col_name}', op='{op}', val={num_val})")
                continue
            elif has_extra_sheet_name:
                # 只移除第三个位置参数，保留前两个
                new_args = [file_path_arg, target_value_arg]
                for arg in raw_args[3:]:
                    stripped_arg = arg.strip()
                    if stripped_arg.startswith('sheet_name=') or stripped_arg.startswith('output_path='):
                        new_args.append(stripped_arg)

                # 用原始引擎变量重建调用行，保留原行的三元组解包形式
                new_call = f'{indent}{engine_var}.filter_by_value({", ".join(new_args)})'
                # 检查原行是否有三元组解包（status, xxx, msg = ...）
                unpack_match = re.match(r'^(\s*status\s*,\s*(?:\w+)\s*,\s*\w+\s*=\s*)', line)
                if unpack_match:
                    new_call = f'{unpack_match.group(1)}{engine_var}.filter_by_value({", ".join(new_args)})'
                fixed_lines.append(new_call)
                logger.info(f"修正8k: 移除 filter_by_value 的多余位置参数（第3个参数为sheet名）")
                continue

            fixed_lines.append(line)
        return '\n'.join(fixed_lines)

    code_to_exec = fix_filter_by_value_sql_condition(code_to_exec)

    # 修正10: try-except 移除 + 状态检查插入
    try_pat = re.compile(
        rf'^(\s*)try\s*:\s*\n'
        rf'(^\s*\w+\.(?:{METHODS_REGEX})\s*\([^\n]*\)\s*)\n'
        rf'(^\s*except[\s\S]*?\n)(?=\s*[^\s]|\Z)',
        re.MULTILINE
    )

    def remove_try_except(match):
        indent = match.group(1)
        call = match.group(2).strip()
        if not call.startswith('status,'):
            idx = call.find('.')
            if idx > 0:
                engine_part = call[idx:]
                call = f'{indent}status, df, msg = {engine_part}'
        return call + '\n'

    code_to_exec = try_pat.sub(remove_try_except, code_to_exec)

    lines = code_to_exec.split('\n')
    new_lines = []
    read_methods = ['read_excel', 'read_word']
    for i, line in enumerate(lines):
        new_lines.append(line)
        if any(f'.{m}(' in line for m in read_methods):
            if i + 1 < len(lines) and 'if status' in lines[i + 1]:
                continue
            if 'if status' not in line:
                var_match = re.search(r'status,\s*(\w+),\s*msg\s*=\s*\w+\.(?:read_excel|read_word)', line)
                data_var = var_match.group(1) if var_match else 'df'
                new_lines.append('if status != "success":')
                new_lines.append(f'    print(f"读取失败: {{msg}}")')
    code_to_exec = '\n'.join(new_lines)

    # 修正14: 循环变量作用域保护
    def fix_loop_variable_scope(code):
        lines = code.split('\n')
        insertions = []
        for i, line in enumerate(lines):
            if not re.match(r'^\s*for\s+\w+\s+in\s+', line):
                continue
            loop_indent = len(line) - len(line.lstrip())
            loop_start = i
            loop_end = loop_start + 1
            while loop_end < len(lines):
                cl = lines[loop_end]
                if not cl.strip():
                    loop_end += 1
                    continue
                ci = len(cl) - len(cl.lstrip())
                if ci <= loop_indent and not cl.strip().startswith(('#', 'else:', 'elif', 'except', 'finally')):
                    break
                loop_end += 1
            loop_code = '\n'.join(lines[loop_start:loop_end])
            assigned = set(re.findall(r'status,\s*(\w+),\s*msg\s*=\s*\w+\.\w+\s*\(', loop_code))
            after_code = '\n'.join(lines[loop_end:])
            for var in assigned:
                if re.search(rf'\b{var}\b(?!\s*=)', after_code):
                    insertions.append((loop_start, f'{" " * loop_indent}{var} = None  # 循环内可能未赋值'))
        for pos, ln in sorted(insertions, reverse=True):
            lines.insert(pos, ln)
        return '\n'.join(lines)

    code_to_exec = fix_loop_variable_scope(code_to_exec)

    # ========== 修正15：检测并移除编造的API调用 ==========

    # 15a: 移除 pd.ExcelWriter 上下文块
    excel_writer_pat = re.compile(
        r'^[ \t]*with\s+pd\.ExcelWriter\s*\([^)]*\)\s*(?:as\s+\w+\s*)?:\s*\n'
        r'((?:[ \t]+.*\n)*?)'
        r'(?=^[^\t ]|\Z)',
        re.MULTILINE
    )
    if excel_writer_pat.search(code_to_exec):
        code_to_exec = excel_writer_pat.sub('', code_to_exec)
        logger.info("修正15a: 移除编造的 pd.ExcelWriter 上下文块")

    # 预提取df列名（供15e使用）
    pre_extracted_columns = []
    for line in code_to_exec.split('\n'):
        matches1 = re.findall(r"df\[[\'\"](\w+)[\'\"]\]", line)
        pre_extracted_columns.extend(matches1)
        matches2 = re.findall(r"df\.groupby\([\'\"](\w+)[\'\"]\)", line)
        pre_extracted_columns.extend(matches2)
        # 从 .agg({'列名': ...}) 中提取列名
        agg_matches = re.findall(r"\.agg\s*\(\s*\{['\"](\w+)['\"]\s*:", line)
        pre_extracted_columns.extend(agg_matches)
        # 从 .groupby('x')['y'] 链式调用中提取值列名
        chain_matches = re.findall(r"\.groupby\s*\(\s*[\'\"](\w+)[\'\"]\s*\)\s*\[[\'\"](\w+)[\'\"]\]", line)
        for g, v in chain_matches:
            if v not in pre_extracted_columns:
                pre_extracted_columns.append(v)
        plot_match = re.search(r"df\.plot\((.*?)\)", line)
        if plot_match:
            args_str = plot_match.group(1)
            x_matches = re.findall(r"\bx\s*=\s*['\"](\w+)['\"]", args_str)
            y_matches = re.findall(r"\by\s*=\s*['\"](\w+)['\"]", args_str)
            pre_extracted_columns.extend(x_matches)
            pre_extracted_columns.extend(y_matches)
    
    seen_cols = set()
    pre_extracted_columns = [c for c in pre_extracted_columns if not (c in seen_cols or seen_cols.add(c))]
    if pre_extracted_columns:
        logger.info(f"预提取df列名: {pre_extracted_columns}（供修正15e使用）")

    # 15b: 移除 matplotlib 代码块
    has_matplotlib_import = bool(re.search(
        r'^[ \t]*(?:import\s+matplotlib\b|from\s+matplotlib\b)', code_to_exec, re.MULTILINE
    ))
    has_plt_calls = bool(re.search(
        r'^[ \t]*(?:plt\.|ax\.)\w+\s*\(', code_to_exec, re.MULTILINE
    ))

    if has_matplotlib_import or has_plt_calls:
        code_to_exec = re.sub(
            r'^[ \t]*import\s+matplotlib[^\n]*\n', '', code_to_exec, flags=re.MULTILINE
        )
        code_to_exec = re.sub(
            r'^[ \t]*from\s+matplotlib[^\n]*\n', '', code_to_exec, flags=re.MULTILINE
        )
        for aux in ['io', 'base64', 'PIL']:
            code_to_exec = re.sub(
                rf'^[ \t]*(?:import\s+{aux}\b|from\s+{aux}\s+import[^\n]*)\n',
                '', code_to_exec, flags=re.MULTILINE
            )

        lines_15b = code_to_exec.split('\n')
        removed_any = False
        delete_flags = [False] * len(lines_15b)

        for i, line in enumerate(lines_15b):
            stripped = line.strip()
            if not stripped or stripped.startswith('#'):
                continue
            elif re.match(r'^[ \t]*import\s+matplotlib(?:\.pyplot)?\s*(?:as\s+\w+)?', line):
                delete_flags[i] = True
                removed_any = True
                logger.debug(f"修正15b: 删除 matplotlib import: {line.strip()}")
            elif re.match(r'^[ \t]*plt\.\w+\s*\(', line):
                delete_flags[i] = True
                removed_any = True
            elif re.match(r'^[ \t]*ax\.\w+\s*\(', line):
                delete_flags[i] = True
                removed_any = True
            elif re.match(r'^[ \t]*\w+\s*(?:,\s*\w+)*\s*=\s*plt\.\w+\s*\(', line):
                delete_flags[i] = True
                removed_any = True
            elif re.match(r'^[ \t]*\w+\.plot\s*\(', line):
                delete_flags[i] = True
                removed_any = True
            elif re.match(r'^[ \t]*img\w*\s*=\s*(?:BytesIO|io\.BytesIO)\s*\(', line):
                delete_flags[i] = True
                removed_any = True
            elif re.match(r'^[ \t]*img\w*\.seek\s*\(', line):
                delete_flags[i] = True
                removed_any = True
            elif re.match(r'^[ \t]*img\w*_base64\s*=', line):
                delete_flags[i] = True
                removed_any = True
            elif re.match(r'^[ \t]*fig\.\w+\s*\(', line):
                delete_flags[i] = True
                removed_any = True

        for i, line in enumerate(lines_15b):
            if delete_flags[i]:
                stripped_line = line.strip()
                if '(' in stripped_line and not stripped_line.endswith(')'):
                    j = i + 1
                    scan_count = 0
                    while j < len(lines_15b) and scan_count < 10:
                        next_stripped = lines_15b[j].strip()
                        next_indent = len(lines_15b[j]) - len(lines_15b[j].lstrip())
                        current_indent = len(line) - len(line.lstrip())
                        
                        if not next_stripped:
                            break
                        if next_indent <= current_indent:
                            if re.match(r'^(?:if|elif|else|for|while|try|except|finally|with|def|class)\b', next_stripped):
                                break
                        
                        is_param_line = False
                        if next_indent > current_indent:
                            if re.match(r'^\s*df\[[\'"].*?[\'"]\]\s*,?\s*$', next_stripped):
                                is_param_line = True
                            elif re.match(r'^\s*\w+\s*=\s*[\'"]?\w+[\'"]?\s*,?\s*$', next_stripped):
                                is_param_line = True
                            elif re.match(r'^\s*\)\s*$', next_stripped):
                                is_param_line = True
                            elif re.match(r'^\s*,\s*$', next_stripped):
                                is_param_line = True
                        
                        if is_param_line:
                            delete_flags[j] = True
                            j += 1
                            scan_count += 1
                        else:
                            break

        cleaned_lines = [line for i, line in enumerate(lines_15b) if not delete_flags[i]]
        code_to_exec = '\n'.join(cleaned_lines)
        if removed_any:
            logger.info("修正15b: 移除 matplotlib 代码块")

    # 15b2: 移除直接使用 pptx 库创建图表的代码块
    has_pptx_import = bool(re.search(
        r'^[ \t]*from\s+pptx\s+import\s+', code_to_exec, re.MULTILINE
    ))
    has_pptx_usage = bool(re.search(
        r'\bPresentation\s*\(\s*\)|\bCategoryChartData\s*\(\s*\)|\bInches\s*\(', code_to_exec
    ))

    if has_pptx_import and has_pptx_usage:
        logger.info("修正15b2: 检测到直接使用 pptx 库创建图表，准备移除")
        lines_15b2 = code_to_exec.split('\n')
        delete_flags_pptx = [False] * len(lines_15b2)
        removed_pptx = False

        for i, line in enumerate(lines_15b2):
            stripped = line.strip()
            if not stripped or stripped.startswith('#'):
                continue
            # 移除 pptx 相关导入（包括 from pptx.chart.data import ... 等子模块）
            elif re.match(r'^[ \t]*from\s+pptx(?:\.\w+)*\s+import\s+', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            # 移除创建 Presentation 对象
            elif re.match(r'^[ \t]*\w+\s*=\s*Presentation\s*\(\s*\)', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            # 移除 slide_layout 相关
            elif re.match(r'^[ \t]*\w+\s*=\s*\w+\.slide_layouts\[', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            # 移除 add_slide
            elif re.match(r'^[ \t]*\w+\s*=\s*\w+\.slides\.add_slide\s*\(', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            # 移除 title/shapes 操作
            elif re.match(r'^[ \t]*\w+\s*=\s*\w+\.shapes\.title', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            elif re.match(r'^[ \t]*\w+\s*=\s*\w+(?:\.shapes)?\.placeholders\[', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            elif re.match(r'^[ \t]*\w+\.text\s*=\s*', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            # 移除 CategoryChartData
            elif re.match(r'^[ \t]*\w+\s*=\s*CategoryChartData\s*\(\s*\)', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            elif re.match(r'^[ \t]*\w+\.categories\s*=\s*', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            elif re.match(r'^[ \t]*\w+\.add_series\s*\(', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            # 移除 Inches 和 add_chart/insert_chart
            elif re.match(r'^[ \t]*\w+\s*,\s*\w+\s*,\s*\w+\s*,\s*\w+\s*=\s*Inches\s*\(', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
            elif re.match(r'^[ \t]*\w+\s*=\s*\w+\.(?:shapes\.)?(?:add_chart|insert_chart)\s*\(', line):
                delete_flags_pptx[i] = True
                removed_pptx = True
                # 检查多行调用
                j = i + 1
                while j < len(lines_15b2):
                    next_line = lines_15b2[j]
                    next_stripped = next_line.strip()
                    if not next_stripped:
                        j += 1
                        continue
                    next_indent = len(next_line) - len(next_line.lstrip())
                    current_indent = len(line) - len(line.lstrip())
                    if next_indent > current_indent or next_stripped.startswith(')'):
                        delete_flags_pptx[j] = True
                        j += 1
                        if next_stripped.endswith(')') or next_stripped == ')':
                            break
                    else:
                        break
            # 移除 prs.save()
            elif re.match(r'^[ \t]*\w+\.save\s*\(', line):
                delete_flags_pptx[i] = True
                removed_pptx = True

        cleaned_lines_pptx = [line for i, line in enumerate(lines_15b2) if not delete_flags_pptx[i]]
        code_to_exec = '\n'.join(cleaned_lines_pptx)

        # 二次清理：级联传播 + 死变量检测
        # 阶段1（级联传播）：从被删除行赋值的变量出发，迭代标记引用无效变量的行为无效
        # 阶段2（死变量检测）：在清理后的代码中，检测赋值后从未被其他有效行使用的变量

        # 收集被删除行赋值的变量名 → 无效变量种子
        invalid_vars = set()
        for i, line in enumerate(lines_15b2):
            if delete_flags_pptx[i]:
                assign_match = re.match(r'^[ \t]*(\w+)\s*=\s*.+', line)
                if assign_match:
                    invalid_vars.add(assign_match.group(1))

        if invalid_vars:
            remaining = code_to_exec.split('\n')
            removed_indices = set()

            # 阶段1：级联传播
            changed = True
            while changed:
                changed = False
                for j, rline in enumerate(remaining):
                    if j in removed_indices:
                        continue
                    stripped = rline.strip()
                    if not stripped or stripped.startswith('#'):
                        continue
                    # 先提取 f-string 中的变量（如 f"...{var}..."）
                    fstring_vars = re.findall(r'f["\'][^"\']*?\{(\w+)\}', rline)
                    rline_no_strings = re.sub(r'["\'][^"\']*["\']', '', rline)
                    # 将 f-string 变量添加回去以便检测
                    if fstring_vars:
                        rline_no_strings += ' ' + ' '.join(fstring_vars)
                    refs_invalid = any(
                        re.search(rf'\b{re.escape(iv)}\b', rline_no_strings)
                        for iv in invalid_vars
                    )
                    if refs_invalid:
                        removed_indices.add(j)
                        changed = True
                        assign_match = re.match(r'^[ \t]*(\w+)\s*=\s*.+', rline)
                        if assign_match:
                            invalid_vars.add(assign_match.group(1))

            # 阶段2：死变量检测
            # 在未被删除的行中，找出赋值了但从未被其他未删除行有效使用的变量
            active_lines = [(j, remaining[j]) for j in range(len(remaining)) if j not in removed_indices]
            # 收集所有活跃行中赋值的变量
            active_assigned = {}
            for j, aline in active_lines:
                assign_match = re.match(r'^[ \t]*(\w+)\s*=\s*.+', aline)
                if assign_match:
                    var_name = assign_match.group(1)
                    active_assigned.setdefault(var_name, []).append(j)

            # 收集活跃行中"使用"了的变量（排除自身赋值行和注释）
            # 使用 = 变量出现在非赋值位置的行中（作为函数参数、属性访问等）
            all_used_vars = set()
            for j, aline in active_lines:
                # 先提取 f-string 中的变量
                fstring_vars = re.findall(r'f["\'][^"\']*?\{(\w+)\}', aline)
                aline_no_str = re.sub(r'["\'][^"\']*["\']', '', aline)
                # 将 f-string 变量添加回去
                if fstring_vars:
                    aline_no_str += ' ' + ' '.join(fstring_vars)
                assign_match = re.match(r'^[ \t]*(\w+)\s*=\s*.+', aline)
                left_var = assign_match.group(1) if assign_match else None
                for token in re.findall(r'\b([a-zA-Z_]\w*)\b', aline_no_str):
                    if token != left_var:  # 排除赋值左侧的变量自身
                        all_used_vars.add(token)

            # 找出"只在赋值中出现"的变量 → 这些变量赋值后从未被其他代码使用
            dead_assigned_vars = set()
            for var_name in active_assigned:
                if var_name not in all_used_vars and var_name not in {
                    'df', 'status', 'msg', 'engine', 'excel_path', 'grouped_df',
                    # groupby 相关变量：可能被修正15e识别用于生成图表
                    'monthly_sales', 'grouped_data', 'stats', 'summary',
                    'agg_result', 'pivot_data', 'chart_data', 'result_df',
                }:
                    # 额外安全检查：如果赋值行包含 groupby，不视为死变量
                    assign_lines = active_assigned.get(var_name, [])
                    has_groupby = any(
                        '.groupby(' in remaining[j] or '.groupby (' in remaining[j]
                        for j in assign_lines
                    )
                    if has_groupby:
                        continue
                    dead_assigned_vars.add(var_name)
                    # 额外安全检查：确保这个变量不是被其他修正步骤需要的
                    # 排除常见的有效变量名
                    dead_assigned_vars.add(var_name)

            if dead_assigned_vars:
                for j, aline in active_lines:
                    assign_match = re.match(r'^[ \t]*(\w+)\s*=\s*.+', aline)
                    if assign_match and assign_match.group(1) in dead_assigned_vars:
                        removed_indices.add(j)

            # 根据所有被删除的行，找出引用了死变量的 print 语句也一并删除
            if dead_assigned_vars:
                for j, aline in active_lines:
                    if j in removed_indices:
                        continue
                    # 先提取 f-string 中的变量
                    fstring_vars = re.findall(r'f["\'][^"\']*?\{(\w+)\}', aline)
                    aline_no_str = re.sub(r'["\'][^"\']*["\']', '', aline)
                    # 将 f-string 变量添加回去
                    if fstring_vars:
                        aline_no_str += ' ' + ' '.join(fstring_vars)
                    refs_dead = any(
                        re.search(rf'\b{re.escape(dv)}\b', aline_no_str)
                        for dv in dead_assigned_vars
                    )
                    if refs_dead and re.match(r'^[ \t]*print\s*\(', aline):
                        removed_indices.add(j)

            if removed_indices:
                final_lines = [line for i, line in enumerate(remaining) if i not in removed_indices]
                code_to_exec = '\n'.join(final_lines)
                logger.info(f"修正15b2: 级联清理残留代码 ({len(removed_indices)} 行)")

        # 阶段3：清理引用了已删除 import 中标识符的行
        # 例如：from pptx import ... 被删了，但 ChartData()、Inches() 等标识符仍在代码中
        deleted_import_names = set()
        for i, line in enumerate(lines_15b2):
            if delete_flags_pptx[i]:
                imp_match = re.match(r'^[ \t]*from\s+pptx(?:\.\w+)*\s+import\s+(.+)', line)
                if imp_match:
                    # 解析导入的标识符（处理 "from pptx import A, B" 和 "from pptx.chart.data import ChartData"）
                    for name in re.findall(r'\b([A-Z]\w*)\b', imp_match.group(1)):
                        deleted_import_names.add(name)

        if deleted_import_names:
            lines_phase3 = code_to_exec.split('\n')
            removed_phase3 = 0
            for j, line in enumerate(lines_phase3):
                stripped = line.strip()
                if not stripped or stripped.startswith('#'):
                    continue
                for imp_name in deleted_import_names:
                    # 匹配直接使用导入标识符的模式：ChartData()、Inches() 等
                    if re.search(rf'\b{re.escape(imp_name)}\s*\(', line):
                        # 但不要误删注释行（已跳过）和正常的变量赋值行中的字符串
                        lines_phase3[j] = None  # 标记删除
                        removed_phase3 += 1
                        break
            if removed_phase3 > 0:
                code_to_exec = '\n'.join(line for line in lines_phase3 if line is not None)
                logger.info(f"修正15b2: 清理已删除import的残留引用 ({removed_phase3} 行)")

        if removed_pptx:
            logger.info("修正15b2: 已移除直接使用 pptx 库的代码块")

    # 15c: 移除编造的引擎方法调用（白名单机制）
    LEGAL_METHODS_PATTERN = r'(?:' + '|'.join(ENGINE_METHODS) + r')'
    # 支持4种形式：
    #   (1) engine.xxx()          — 普通调用
    #   (2) var = engine.xxx()    — 赋值调用
    #   (3) with engine.xxx(...) as var:  — 上下文管理器
    #   (4) data, _ = engine.xxx(...)  — 多元组解包

    # 15c-1: 移除 "with xxx_engine.fabricated_method(...) as var:" 上下文块
    # 先检测 with 语句行，如果引擎方法不在白名单内，则标记删除整块（含缩进体）
    with_fab_pat = re.compile(
        r'^([ \t]*)with\s+(?:engine|\w+_engine)\.(?!(?:' + '|'.join(ENGINE_METHODS) + r')\s*\()(\w[\w]*)\s*\([^)]*\)\s*(?:as\s+\w+\s*)?:\s*$',
        re.MULTILINE
    )
    with_matches = list(with_fab_pat.finditer(code_to_exec))
    if with_matches:
        lines_to_remove = set()
        code_lines = code_to_exec.split('\n')
        for wm in reversed(with_matches):
            with_start_line = code_to_exec[:wm.start()].count('\n')
            with_indent = len(wm.group(1))
            lines_to_remove.add(with_start_line)
            # 删除整个 with 块体（所有缩进大于 with_indent 的连续行）
            j = with_start_line + 1
            while j < len(code_lines):
                stripped_cl = code_lines[j].strip()
                if not stripped_cl:
                    j += 1
                    lines_to_remove.add(j - 1)
                    continue
                cl_indent = len(code_lines[j]) - len(code_lines[j].lstrip())
                if cl_indent > with_indent:
                    lines_to_remove.add(j)
                    j += 1
                else:
                    break
            logger.info(f"修正15c: 移除编造的引擎上下文块 (with ...{wm.group(2)}...)")
        code_lines_new = [l for i, l in enumerate(code_lines) if i not in lines_to_remove]
        code_to_exec = '\n'.join(code_lines_new)

    # 15c-2: 移除普通编造的引擎方法调用（engine.xxx() 和 var = engine.xxx()）
    fab_pat = r'^[ \t]*(?:\w+\s*,?\s*=\s*)?(?:engine|\w+_engine)\.(?!(?:' + '|'.join(ENGINE_METHODS) + r')\s*\()\w[\w]*\s*\([^)]*\)\s*$'
    matches = list(re.finditer(fab_pat, code_to_exec, re.MULTILINE))
    for match in reversed(matches):
        method_call = match.group(0).strip()
        code_to_exec = code_to_exec[:match.start()] + code_to_exec[match.end():]
        logger.info(f"修正15c: 移除编造的引擎方法 ({method_call})")

    # 修正8m: Word表格数据提取逻辑修复（capture标志位模式）
    # 问题：模型用 "if '关键词' in line: result.append(line.split('分隔符')[N])" 提取Word表格数据
    # 根因：
    #   1. Word文档中的表格用 \t 分隔列，按 \n 分隔行
    #   2. 模型假设每行数据都包含表头关键词（如"待办事项"），但实际只有表头行包含
    #   3. 数据行不包含关键词 → 全被跳过
    #   4. 即使表头行匹配了，split的分隔符也可能不对
    #
    # 修复策略：检测这种错误模式，重写为 capture 标志位模式
    def fix_word_table_extraction(code):
        lines = code.split('\n')
        new_lines = []
        i = 0

        while i < len(lines):
            line = lines[i]

            extract_pattern = re.compile(
                r'^(\s*)if\s+["\']([^"\']+)["\']\s+in\s+(\w+)\s*:\s*$'
            )
            match = extract_pattern.match(line)

            if not match:
                new_lines.append(line)
                i += 1
                continue

            indent_str = match.group(1)
            indent = len(indent_str)
            keyword = match.group(2)
            loop_var = match.group(3)

            has_append_split = False
            split_separator = None
            look_ahead_end = min(i + 10, len(lines))

            split_vars = {}
            for j in range(i + 1, look_ahead_end):
                la_line = lines[j]
                la_indent = len(la_line) - len(la_line.lstrip())
                if la_indent <= indent and la_line.strip():
                    break
                sm = re.search(rf'(\w+)\s*=\s*{re.escape(loop_var)}\.split\(["\']([^"\']+)["\']', la_line)
                if sm:
                    split_vars[sm.group(1)] = sm.group(2)

            for j in range(i + 1, look_ahead_end):
                la_line = lines[j]
                la_indent = len(la_line) - len(la_line.lstrip())
                if la_indent <= indent and la_line.strip():
                    break
                am = re.search(rf'(\w+)\.append\(', la_line)
                if am:
                    append_var = am.group(1)
                    for svar, ssep in split_vars.items():
                        if svar in la_line:
                            has_append_split = True
                            split_separator = ssep
                            break
                    if has_append_split:
                        break
                    if split_vars:
                        has_append_split = True
                        split_separator = list(split_vars.values())[0]
                        break

            if not has_append_split:
                new_lines.append(line)
                i += 1
                continue

            logger.warning(
                f"修正8m: 检测到错误的表格提取模式 "
                f"(keyword='{keyword}', var='{loop_var}', separator='{split_separator}')"
            )

            # 检测此 if 是否已在 for xxx.split('\n') 循环内
            # 如果是，不需要生成新的 for 循环（避免嵌套），直接用已有迭代变量
            in_existing_loop = False
            existing_line_var = None
            loop_container_var = None  # .split() 的宿主变量（如 content），避免用迭代变量自身调用 split
            for look_back in range(i - 1, max(0, i - 10), -1):
                lb_line = lines[look_back].strip()
                lb_indent = len(lines[look_back]) - len(lines[look_back].lstrip())
                if lb_indent < indent and lb_line.endswith(':'):
                    # 找到了外层控制语句，检查是否是 for ... .split('\n') 循环
                    for_match = re.match(r'for\s+(\w+)\s+in\s+(\w+)\.\s*split', lb_line)
                    if for_match:
                        in_existing_loop = True
                        existing_line_var = for_match.group(1)
                        loop_container_var = for_match.group(2)
                    break
                elif lb_indent >= indent:
                    continue
                else:
                    break

            block_end = i + 1
            while block_end < len(lines):
                bl = lines[block_end]
                bl_stripped = bl.strip()
                if not bl_stripped:
                    block_end += 1
                    continue
                bl_indent_len = len(bl) - len(bl.lstrip())
                if bl_indent_len <= indent:
                    break
                block_end += 1

            # 如果已在 for ... .split() 循环内，将替换范围扩展到包含整个外层循环
            # 这样可以一次性删除旧循环和残留代码，避免缩进冲突
            loop_indent = indent
            if in_existing_loop:
                # 外层 for 循环的缩进比 if 块少一层
                # 向上找 for 行的缩进，向下找到该层级的结束位置
                for look_back in range(i - 1, max(0, i - 10), -1):
                    lb_line = lines[look_back].strip()
                    lb_indent_val = len(lines[look_back]) - len(lines[look_back].lstrip())
                    if lb_indent_val < indent and re.match(r'for\s+\w+\s+in\s+', lb_line):
                        loop_indent = lb_indent_val
                        i = look_back  # 将起始点移到 for 行
                        # 重新计算 block_end 到 for 循环结束的位置
                        block_end = i + 1
                        while block_end < len(lines):
                            bl2 = lines[block_end]
                            bl2_s = bl2.strip()
                            if not bl2_s:
                                block_end += 1
                                continue
                            bl2_ind = len(bl2) - len(bl2.lstrip())
                            if bl2_ind <= loop_indent:
                                break
                            block_end += 1
                        break

            target_column_hint = keyword
            instruction_lower = original_instruction.lower() if original_instruction else ""
            column_name_hints = {
                '待办': '待办事项', '任务': '任务内容', '决议': '决议事项',
                '议题': '议题', '议程': '议程项', '行动': '行动项',
                '问题': '问题描述', '风险': '风险描述',
            }
            for hint, col_name in column_name_hints.items():
                if hint in keyword or hint in instruction_lower:
                    target_column_hint = col_name
                    break

            # 根据是否已在 for xxx.split 循环内，选择不同的代码生成策略
            if in_existing_loop:
                line_var = existing_line_var or 'line'
                # 使用 for 循环的缩进级别
                loop_indent_str = ' ' * loop_indent
                inner_indent_str = ' ' * (loop_indent + 4)
                capture_code = (
                    f"{loop_indent_str}# [修正8m] 使用 capture 标志位模式提取表格数据\n"
                    f"{loop_indent_str}headers = None\n"
                    f"{loop_indent_str}table_rows = []\n"
                    f"{loop_indent_str}capture = False\n"
                    f"{loop_indent_str}for {line_var} in {loop_container_var or loop_var}.split('\\n'):\n"
                    f"{inner_indent_str}{line_var} = {line_var}.strip()\n"
                    f"{inner_indent_str}if not {line_var}:\n"
                    f"{inner_indent_str}    continue\n"
                    f"{inner_indent_str}if '{keyword}' in {line_var} and '\\t' in {line_var} and headers is None:\n"
                    f"{inner_indent_str}    headers = {line_var}.split('\\t')\n"
                    f"{inner_indent_str}    capture = True\n"
                    f"{inner_indent_str}    continue\n"
                    f"{inner_indent_str}elif capture and '\\t' in {line_var}:\n"
                    f"{inner_indent_str}    table_rows.append({line_var}.split('\\t'))\n"
                    f"{inner_indent_str}elif capture and '\\t' not in {line_var}:\n"
                    f"{inner_indent_str}    break\n"
                    f"{inner_indent_str}else:\n"
                    f"{inner_indent_str}    pass\n"
                )
                post_loop_code = (
                    f"\n{loop_indent_str}if table_rows:\n"
                    f"{inner_indent_str}df = pd.DataFrame(table_rows, columns=headers)\n"
                    f"{inner_indent_str}print(f\"成功提取 {{len(df)}} 条{target_column_hint}记录\")\n"
                    f"{loop_indent_str}else:\n"
                    f"{inner_indent_str}print(f\"未找到包含'{keyword}'的表格数据\")\n"
                    f"{inner_indent_str}df = pd.DataFrame(columns=['{target_column_hint}'])\n"
                )
            else:
                line_var = 'line'
                capture_code = (
                f"{indent_str}# [修正8m] 使用 capture 标志位模式提取表格数据\n"
                f"{indent_str}headers = None\n"
                f"{indent_str}table_rows = []\n"
                f"{indent_str}capture = False\n"
                f"{indent_str}for line in {loop_var}.split('\\n'):\n"
                f"{indent_str}    line = line.strip()\n"
                f"{indent_str}    if not line:\n"
                f"{indent_str}        continue\n"
                f"{indent_str}    if '{keyword}' in line and '\\t' in line and headers is None:\n"
                f"{indent_str}        headers = line.split('\\t')\n"
                f"{indent_str}        capture = True\n"
                f"{indent_str}        continue\n"
                f"{indent_str}    elif capture and '\\t' in line:\n"
                f"{indent_str}        table_rows.append(line.split('\\t'))\n"
                f"{indent_str}    elif capture and '\\t' not in line:\n"
                f"{indent_str}        break\n"
                f"{indent_str}if table_rows:\n"
                f"{indent_str}    df = pd.DataFrame(table_rows, columns=headers)\n"
                f"{indent_str}    print(f\"成功提取 {{len(df)}} 条{target_column_hint}记录\")\n"
                f"{indent_str}else:\n"
                f"{indent_str}    print(f\"未找到包含'{keyword}'的表格数据\")\n"
                f"{indent_str}    df = pd.DataFrame(columns=['{target_column_hint}'])\n"
                )

            # 当在已有的 for ... .split() 循环内时，需要从 new_lines 中
            # 回溯删除旧的 for 循环行和其体内容（之前迭代已追加到 new_lines）
            # 因为 i 已被调整到 for 行的位置
            if in_existing_loop:
                # 从 new_lines 末尾回溯，删除从 for 行开始的所有行（包括 pass 等）
                # 注意：只删缩进 > loop_indent 的行，保留同层的变量赋值（如 todo_list = []）
                while new_lines:
                    last_line = new_lines[-1]
                    last_ind = len(last_line) - len(last_line.lstrip())
                    if last_ind > loop_indent:
                        new_lines.pop()
                    elif last_ind == loop_indent and re.match(r'\s*(for\s|if\s|else)', last_line):
                        # 删除 for/if/else 控制语句本身
                        new_lines.pop()
                        break
                    elif last_ind <= loop_indent:
                        break
                    else:
                        new_lines.pop()
                        break

            new_lines.append(capture_code)
            if in_existing_loop:
                new_lines.append(post_loop_code)
            i = block_end

            # 残留代码清理：消费被替换块之后的无用行
            # 但保留保存/输出类操作（to_excel/to_csv/save/write等），避免丢失结果写入
            save_keywords = ('.to_excel(', '.to_csv(', '.save(',
                             '.write(', 'engine.save_data(', 'engine.write_data(')
            clean_indent = loop_indent if in_existing_loop else indent
            while i < len(lines):
                residual = lines[i]
                r_stripped = residual.strip()
                if not r_stripped:
                    i += 1
                    continue
                r_indent = len(residual) - len(residual.lstrip())
                if r_indent > clean_indent:
                    i += 1
                    continue
                elif r_indent == clean_indent and in_existing_loop:
                    # 同层残留：但保存/输出操作必须保留
                    if any(kw in r_stripped for kw in save_keywords):
                        new_lines.append(residual)
                        i += 1
                        continue
                    i += 1
                    continue
                elif r_indent == clean_indent:
                    # 非循环场景的同层残留：同样保留保存操作
                    if any(kw in r_stripped for kw in save_keywords):
                        new_lines.append(residual)
                        i += 1
                        continue
                    i += 1
                    continue
                else:
                    break

            logger.info(f"修正8m: 已将关键词匹配模式替换为 capture 标志位模式")

        return '\n'.join(new_lines)

    code_to_exec = fix_word_table_extraction(code_to_exec)

    # 15d: 空代码块检测与 pass 插入
    inserted_pass = False
    lines_after_removal = code_to_exec.split('\n')
    control_indents = []
    insert_positions = []

    for idx, line in enumerate(lines_after_removal):
        stripped = line.strip()
        if not stripped:
            continue
        current_indent = len(line) - len(line.lstrip())
        is_control_stmt = False
        if not stripped.startswith('#') and re.match(
            r'^(?:if|elif|else|for|while|try|except|finally|with|def|class)\b',
            stripped
        ) and stripped.endswith(':'):
            is_control_stmt = True
        if not is_control_stmt:
            remaining = []
            for ctrl_indent, ctrl_start_pos in control_indents:
                check_indent = 0 if stripped.startswith('#') else current_indent
                if check_indent > ctrl_indent:
                    remaining.append((ctrl_indent, ctrl_start_pos))
                else:
                    pass_line = ' ' * (ctrl_indent + 4) + 'pass'
                    insert_positions.append((idx, pass_line, ctrl_start_pos))
            control_indents = remaining
        if is_control_stmt:
            control_indents.append((current_indent, idx))

    for ctrl_indent, ctrl_start_pos in control_indents:
        pass_line = ' ' * (ctrl_indent + 4) + 'pass'
        insert_positions.append((len(lines_after_removal), pass_line, ctrl_start_pos))

    if insert_positions:
        inserted_pass = True
        for insert_idx, pass_line, ctrl_start_pos in sorted(insert_positions, key=lambda x: -x[0]):
            lines_after_removal.insert(insert_idx, pass_line)
            logger.info(
                f"修正15d: 检测到空代码块（原始第{ctrl_start_pos + 1}行），"
                f"自动在第{insert_idx + 1}行插入 'pass'"
            )

    code_to_exec = '\n'.join(lines_after_removal)

    # 17: 移除不可用的导入和无效类实例化
    # 场景：用户误输入 Python 路径命令（如 "python.exe office_assistant.py"），
    #       模型生成 from office_assistant import OfficeAssistant，但该类不在执行环境中
    # 策略：检测导入语句中引用的模块/类是否在执行环境可用，不可用则整行删除
    #       并将后续使用该类的地方替换为安全默认值
    _unavailable_imports_removed = False
    # 执行环境中实际可用的顶层名称（来自 instruction_parser._execution_globals）
    _available_names = {
        'ExcelEngine', 'WordEngine', 'PPTEngine', 'get_output_path',
        'excel_engine_module', 'word_engine_module', 'ppt_engine_module', 'common_utils_module',
        'os', 'sys', 'json', 're', 'pathlib',
    }
    _lines_17 = code_to_exec.split('\n')
    _cleaned_lines_17 = []
    _removed_symbols = set()  # 记录被移除的符号名

    for _line in _lines_17:
        _stripped = _line.strip()
        _should_remove = False
        # 检测 import / from ... import 语句
        if _stripped.startswith('import ') or _stripped.startswith('from '):
            # 提取导入的目标模块/类名
            _import_match = re.match(
                r'(?:from\s+(\w+(?:\.\w+)*)\s+)?import\s+(.+)', _stripped
            )
            if _import_match:
                _mod_name = _import_match.group(1) or ''
                _import_targets = _import_match.group(2)
                # 解析导入目标列表（处理多目标导入如 import A, B, C）
                _targets = [t.strip().split(' as ')[0].strip()
                           for t in _import_targets.split(',')
                           if t.strip()]
                # 简化判断：如果 from 的模块不是标准库或已知模块，且导入的类不在白名单中
                if _mod_name and _mod_name not in ('os', 'sys', 'json', 're', 'pathlib',
                                                     'docx', 'openpyxl', 'pptx',
                                                     'pandas', 'numpy', 'matplotlib'):
                    # 非标准库的 from-import，检查导入的类是否在执行环境中
                    _class_targets = [t for t in _targets if not t[0].islower()]
                    _all_unavailable = (
                        len(_class_targets) > 0
                        and all(t not in _available_names for t in _class_targets)
                    )
                    if _all_unavailable and any(not t[0].islower() for t in _targets):
                        _should_remove = True
                        for t in _targets:
                            if not t[0].islower():
                                _removed_symbols.add(t)
                        logger.info(f"修正17: 移除不可用导入语句: {_stripped}")

        if not _should_remove:
            _cleaned_lines_17.append(_line)
        else:
            _unavailable_imports_removed = True

    # 替换使用已移除类名的实例化和调用
    if _removed_symbols:
        for _idx, _cl in enumerate(_cleaned_lines_17):
            _original_cl = _cl
            for _sym in _removed_symbols:
                # 替换 实例化调用 assistant = OfficeAssistant() → pass
                if re.search(rf'\b{re.escape(_sym)}\s*\(', _cl):
                    _indent = len(_cl) - len(_cl.lstrip())
                    _cleaned_lines_17[_idx] = ' ' * _indent + 'pass  # [修正17] 已移除不可用类 ' + _sym + ' 的调用'
                    if _cl != _cleaned_lines_17[_idx]:
                        logger.info(f"修正17: 替换不可用类调用为 pass: {_cl.strip()}")
                    break
                # 替换 变量赋值 assistant = OfficeAssistant → pass
                elif re.search(rf'\s*=\s*{re.escape(_sym)}\b\s*$', _cl):
                    _indent = len(_cl) - len(_cl.lstrip())
                    _cleaned_lines_17[_idx] = ' ' * _indent + 'pass  # [修正17] 已移除不可用类赋值'
                    logger.info(f"修正17: 替换不可用类赋值为 pass: {_cl.strip()}")
                    break
                # 替换 属性访问 para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER → pass
                elif re.search(rf'\b{re.escape(_sym)}\.\w+', _cl):
                    _indent = len(_cl) - len(_cl.lstrip())
                    _cleaned_lines_17[_idx] = ' ' * _indent + 'pass  # [修正17] 已移除不可用类的属性访问'
                    logger.info(f"修正17: 替换不可用类属性访问为 pass: {_cl.strip()}")
                    break

    # 第二阶段：独立扫描 —— 即使导入行被前面的修正规则（如修正1）已删除，
    # 代码中仍可能残留对不可用类的实例化调用，需要一并清理。
    # 场景：from office_assistant import OfficeAssistant 被 修正1 删除，
    #       但 assistant = OfficeAssistant() 残留 → NameError
    if not _removed_symbols:
        # 收集代码中所有大写开头的标识符（可能是类名）
        _all_code_text_17 = '\n'.join(_cleaned_lines_17)
        _potential_class_usages = set(re.findall(r'\b([A-Z]\w*)\s*\(', _all_code_text_17))
        # 过滤：只在 _available_names 中不存在、且不是 Python 内置/常见类型的
        _builtin_or_common = {
            'True', 'False', 'None', 'str', 'int', 'float', 'list', 'dict',
            'set', 'tuple', 'bytes', 'bool', 'type', 'object', 'Exception',
            'ValueError', 'TypeError', 'KeyError', 'AttributeError', 'IndexError',
            'RuntimeError', 'StopIteration', 'NotImplementedError', 'ZeroDivisionError',
            'ArithmeticError', 'OSError', 'IOError', 'FileNotFoundError',
            'RangeError', 'NameError', 'SyntaxError', 'IndentationError',
            'Document', 'DataFrame', 'Series', 'Figure', 'Axes',  # 常见第三方类名
            'pd', 'np', 'plt',  # 常见别名
        }
        # 同时排除代码中通过 def/class 定义过的名称
        _defined_names = set(re.findall(r'^\s*(?:def|class)\s+(\w+)', _all_code_text_17, re.MULTILINE))
        _suspicious_classes = [
            c for c in _potential_class_usages
            if c not in _available_names
            and c not in _builtin_or_common
            and c not in _defined_names
            and c != 'self'  # 排除 self
        ]
        if _suspicious_classes:
            for _idx, _cl in enumerate(_cleaned_lines_17):
                for _sym in _suspicious_classes:
                    if re.search(rf'\b{re.escape(_sym)}\s*\(', _cl):
                        _indent = len(_cl) - len(_cl.lstrip())
                        _cleaned_lines_17[_idx] = (' ' * _indent +
                            f'pass  # [修正17] 移除不可用类 {_sym} 的调用')
                        logger.info(f"修正17(二阶段): 替换不可用类调用为 pass: {_cl.strip()}")
                        _unavailable_imports_removed = True
                        break

    if _unavailable_imports_removed or _removed_symbols:
        code_to_exec = '\n'.join(_cleaned_lines_17)

    # 清理：移除 8m 代码块内被 15d 错误插入的多余 pass
    # 策略：语法验证驱动的暴力清理
    #   1. 找到 8m 标记区域，收集区域内所有 pass 行的索引
    #   2. 尝试全部删除这些 pass → 编译通过则完成
    #   3. 编译失败 → 从后向前逐个恢复（只保留紧跟控制语句的 pass）
    if '[修正8m]' in code_to_exec:
        lines = code_to_exec.split('\n')
        
        # 找标记行
        marker_idx = -1
        marker_indent = -1
        for i, l in enumerate(lines):
            if '[修正8m]' in l:
                marker_idx = i
                marker_indent = len(l) - len(l.lstrip())
                break
        
        if marker_idx >= 0:
            # 找块结束位置：缩进严格小于标记行缩进时才视为退出
            # （8m 内部的赋值/for/if 都与标记行同级，不能误判为退出）
            block_end = len(lines)
            for i in range(marker_idx + 1, len(lines)):
                s = lines[i].strip()
                if not s:
                    continue
                ind = len(lines[i]) - len(lines[i].lstrip())
                if ind < marker_indent:
                    block_end = i
                    break
            
            # 收集 8m 区域内的 pass 行索引
            pass_indices = []
            for i in range(marker_idx + 1, block_end):
                if lines[i].strip() == 'pass':
                    pass_indices.append(i)
            
            if pass_indices:
                # 策略：两阶段处理
                # 阶段1：删除 8m 区域内的所有 pass
                trial_lines = [l for i, l in enumerate(lines) if i not in pass_indices]
                trial_code = '\n'.join(trial_lines)
                
                try:
                    compile(trial_code, '<test_8m>', 'exec')
                    code_to_exec = trial_code
                    logger.info("修正8m-pass: 已清除区域内的所有多余pass")
                except SyntaxError:
                    # 阶段2：全删导致语法错误 → 删完后做标准空块检测，在正确位置补回必要pass
                    insert_pass_at = set()
                    for fi in range(len(trial_lines)):
                        fs = trial_lines[fi].strip()
                        if not re.match(r'^(if|elif|else|for|while|try|except)\b.*:\s*$', fs):
                            continue
                        base_ind = len(trial_lines[fi]) - len(trial_lines[fi].lstrip())
                        has_body = False
                        for fj in range(fi + 1, min(fi + 10, len(trial_lines))):
                            fjs = trial_lines[fj].strip()
                            if not fjs:
                                continue
                            fjind = len(trial_lines[fj]) - len(trial_lines[fj].lstrip())
                            if fjind > base_ind and fjs != 'pass':
                                has_body = True
                                break
                            elif fjind <= base_ind:
                                break
                        if not has_body:
                            insert_pass_at.add(fi)
                    
                    # 在每个需要的位置后插入 pass 行
                    final_lines = []
                    for fi in range(len(trial_lines)):
                        final_lines.append(trial_lines[fi])
                        if fi in insert_pass_at:
                            base_ind = len(trial_lines[fi]) - len(trial_lines[fi].lstrip())
                            final_lines.append(' ' * (base_ind + 4) + 'pass')
                    
                    code_to_exec = '\n'.join(final_lines)
                    logger.info(f"修正8m-pass: 清除全部{len(pass_indices)}个pass后在{len(insert_pass_at)}处补回必要pass")

    # [8m后补充] 修正8m的残留清理可能误删 import pandas as pd，需重新检查
    if 'import pandas as pd' not in code_to_exec and ('DataFrame' in code_to_exec or 'pd.' in code_to_exec):
        code_to_exec = 'import pandas as pd\n' + code_to_exec
        logger.info("修正8m-post: 补回被误删的 import pandas as pd")

    # 修正15e: 图表代码智能重建
    chart_keywords = ['图', 'chart', '可视化', '柱状', '柱形', '条形', '折线', '曲线', '饼', '散点', 'plot', 'graph']
    has_chart_intent = any(kw in original_instruction.lower() for kw in chart_keywords)
    
    if has_chart_intent:
        # 检查代码中是否已经有 generate_chart 调用（未被移除的场景）
        already_has_chart = bool(re.search(r'\.generate_chart\s*\(', code_to_exec))
        if not already_has_chart:
            # 检测图表类型
            chart_type = "bar"
            if any(w in original_instruction for w in ['折线', '曲线', 'line']):
                chart_type = "line"
            elif any(w in original_instruction for w in ['饼', 'pie']):
                chart_type = "pie"
            elif any(w in original_instruction for w in ['散点', 'scatter']):
                chart_type = "scatter"
            
            # 提取文件路径（使用修正后的代码中的路径）
            path_match = re.search(r'["\']([A-Za-z]:[/\w\\.-]+\.(?:xlsx|xls))["\']', code_to_exec)
            output_file = path_match.group(1).replace('\\', '/') if path_match else 'excel_path'
            
            # 提取分组列名（如果有 groupby）
            groupby_match = re.search(r'\.groupby\s*\(\s*["\'](\w+)["\']', code_to_exec)
            group_col = groupby_match.group(1) if groupby_match else None
            
            # 检测是否有 groupby + 聚合（如 groupby("部门").sum()）
            # 不再要求 'grouped_df' 变量名，只要有 groupby + 聚合方法即可
            has_grouped = bool(re.search(r'\.groupby\s*\(\s*["\'](\w+)["\']\s*\)', code_to_exec)) and \
                         bool(re.search(r'\.(sum|mean|count|median|std|min|max|agg)\s*\(', code_to_exec))

            # 动态检测 Excel 引擎变量名（模型可能用 engine 或 excel_engine）
            excel_engine_var = 'engine'
            for pattern in [r'(\w+)\s*=\s*ExcelEngine\s*\(\)', r'status,\s*\w+,\s*\w+\s*=\s*(\w+)\.read_excel']:
                m = re.search(pattern, code_to_exec)
                if m:
                    candidate = m.group(1)
                    if candidate != 'df':  # 排除误匹配
                        excel_engine_var = candidate
                        break
            
            # 从原始指令中提取可能的汇总目标（如"销售额"、"利润"）
            y_col = None
            if len(pre_extracted_columns) >= 2:
                y_candidates = [c for c in pre_extracted_columns[1:] if c != group_col]
                if y_candidates:
                    y_col = y_candidates[0]
            
            # 提取 sheet_name（模型代码中指定的）
            sheet_match = re.search(r'(?:engine\.read_excel|read_excel)\s*\([^)]*sheet_name\s*=\s*["\'](\w+)["\']', code_to_exec)
            sheet_name = sheet_match.group(1) if sheet_match else None
            
            # 从原始指令中提取可能的分组目标（如"产品"、"部门"、"月份"）
            group_hints = ['部门', '产品', '月份', '地区', '区域', '季度', '年份', '类别', '分类']
            instruction_group_col = None
            for hint in group_hints:
                if hint in original_instruction:
                    instruction_group_col = hint
                    break
            
            # 从原始指令中提取可能的数值目标（如"销售额"、"利润"、"数量"）
            value_hints = ['销售额', '利润', '成本', '数量', '金额', '单价', '收入', '总计', '合计']
            instruction_y_col = None
            for hint in value_hints:
                if hint in original_instruction:
                    instruction_y_col = hint
                    break
            
            # 构建图表代码（追加到代码末尾，不插入到if块内）
            if has_grouped and group_col:
                # groupby 场景：使用 groupby_stats 获取干净的 {分组值: 统计值} dict
                effective_y = y_col or instruction_y_col or '销售额'
                chart_code = f"""
# [自动补充] 修正15e: 图表代码重建（原pptx/matplotlib代码已移除）
try:
    # 使用 groupby_stats 获取干净的汇总数据
    stats_status, stats_data, stats_msg = {excel_engine_var}.groupby_stats(
        "{output_file}", group_column="{group_col}",
        value_column="{effective_y}", stats_type="sum"{f', sheet_name="{sheet_name}"' if sheet_name else ''}
    )
    if stats_status == "success":
        chart_status, chart_path, chart_msg = {excel_engine_var}.generate_chart(
            stats_data, x_col="{group_col}", y_col="{effective_y}",
            chart_type="{chart_type}", output_file="{output_file}"
        )
        if chart_status == "success":
            print(f"图表生成成功: {{chart_msg}}")
        else:
            print(f"图表生成失败: {{chart_msg}}")
    else:
        print(f"数据汇总失败: {{stats_msg}}")
except Exception as e:
    print(f"图表生成异常: {{e}}")
"""
            else:
                # 无 groupby 场景：直接传文件路径给 generate_chart，让引擎自己读取数据
                # generate_chart 支持接收文件路径，会自动从文件中读取数据并推断列名
                effective_group = group_col or instruction_group_col
                effective_y = y_col or instruction_y_col
                chart_code = f"""
# [自动补充] 修正15e: 图表代码重建（原pptx/matplotlib代码已移除）
try:
    chart_status, chart_path, chart_msg = {excel_engine_var}.generate_chart(
        "{output_file}"{f', sheet_name="{sheet_name}"' if sheet_name else ''},
        x_col="{effective_group or ''}", y_col="{effective_y or ''}",
        chart_type="{chart_type}"
    )
    if chart_status == "success":
        print(f"图表生成成功: {{chart_msg}}")
    else:
        print(f"图表生成失败: {{chart_msg}}")
except Exception as e:
    print(f"图表生成异常: {{e}}")
"""
            code_to_exec = code_to_exec.rstrip() + '\n' + chart_code
            logger.info(
                f"修正15e: 已追加图表代码 (x_col='{group_col or 'x'}', y_col='{y_col or 'y'}', "
                f"chart_type='{chart_type}')"
            )

    # 修正16: 自动补充写回操作（默认保存到原文件新sheet）
    # 场景：模型只读取+处理了数据但没写回文件，用户看不到结果
    # 条件：有 read_excel + 有 pandas 操作 + 无 save/filter/chart + 无图表意图
    has_read_excel = bool(re.search(r'\.read_excel\s*\(', code_to_exec))
    has_save = bool(re.search(r'\.save_df_to_excel\s*\(', code_to_exec))
    has_filter = bool(re.search(r'\.filter_by_value\s*\(', code_to_exec))
    has_chart = bool(re.search(r'\.generate_chart\s*\(', code_to_exec))
    has_save_ppt = bool(re.search(r'\.save_df_to_ppt\s*\(', code_to_exec))

    if has_read_excel and not has_save and not has_filter and not has_chart and not has_save_ppt and not has_chart_intent:
        has_data_processing = bool(re.search(
            r'\.(groupby|sum|mean|count|agg|merge|sort_values|dropna|fillna|apply|'
            r'pivot_table|value_counts|describe|head|tail|loc|iloc)\b|'
            r'(?:df|data|dataframe|filtered_df|result)\s*\[',
            code_to_exec
        ))
        if has_data_processing:
            # 提取文件路径
            path_match = re.search(r'["\']([A-Za-z]:[/\w\\.-]+\.(?:xlsx|xls))["\']', code_to_exec)
            if path_match:
                file_path = path_match.group(1).replace('\\', '/')

                # 检测 Excel 引擎变量名
                save_engine_var = 'engine'
                for pattern in [r'(\w+)\s*=\s*ExcelEngine\s*\(\)', r'status,\s*\w+,\s*\w+\s*=\s*(\w+)\.read_excel']:
                    m = re.search(pattern, code_to_exec)
                    if m:
                        candidate = m.group(1)
                        if candidate != 'df':
                            save_engine_var = candidate
                            break

                # 检测数据变量名（三元组解包后的数据变量）
                data_var = 'df'
                var_match = re.search(r'status,\s*(\w+),\s*msg\s*=\s*\w+\.read_excel', code_to_exec)
                if var_match:
                    data_var = var_match.group(1)

                # ── 智能选择要保存的变量 ──
                # 优先找"处理后的结果变量"而非原始 df
                # 场景1: result_df = df[df["部门"]=="技术部"] → 保存 result_df
                # 场景2: stats = df.groupby("部门")["KPI"].mean() → 保存 stats
                # 场景3: average_salary = df["工资"].mean() → 标量，不保存
                result_vars = []
                for line in code_to_exec.split('\n'):
                    line = line.strip()
                    # 匹配赋值行：xxx = df[...] 或 xxx = df.groupby(...) 等
                    m = re.match(r'^(\w+)\s*=\s*', line)
                    if m:
                        rhs = line[m.end():]
                        var_name = m.group(1)
                        # 跳过三元组解包变量、引擎实例、原始 df
                        if var_name in ('status', 'msg', data_var, 'engine', 'excel_engine',
                                        'word_engine', 'ppt_engine', 'pd', 'path', 'file_path',
                                        'output_path', 'save_status', 'save_path', 'save_msg',
                                        'chart_status', 'chart_path', 'chart_msg',
                                        'stats_status', 'stats_data', 'stats_msg'):
                            continue
                        # 跳过 print 的 f-string 变量等
                        if not rhs:
                            continue
                        # 检查 RHS 是否引用了 data_var 或进行了数据处理
                        if data_var in rhs or '.groupby(' in rhs or '.agg(' in rhs or \
                           '.mean(' in rhs or '.sum(' in rhs or '.count(' in rhs or \
                           '.sort_values(' in rhs or '.merge(' in rhs:
                            result_vars.append(var_name)

                # 检查结果变量是否是标量（简单 mean/sum/count 结果）
                # 如果最后一个赋值 RHS 包含 .mean()/.sum()/.count() 但没有 groupby → 标量
                save_var = data_var  # 默认保存原始 df
                skip_save = False
                if result_vars:
                    # 取最后一个结果变量（通常是最终结果）
                    last_result_var = result_vars[-1]
                    last_result_line = None
                    for line in code_to_exec.split('\n'):
                        if re.match(rf'^{re.escape(last_result_var)}\s*=', line.strip()):
                            last_result_line = line.strip()
                            break
                    if last_result_line:
                        rhs = last_result_line.split('=', 1)[1]
                        # 判断是否是标量计算（无 groupby 的 mean/sum/count）
                        is_scalar = bool(re.search(r'\.(mean|sum|count|median|std|min|max)\s*\(\s*\)', rhs)) \
                                    and '.groupby(' not in rhs \
                                    and '[' not in rhs  # 排除 df['col'].mean()
                        # 但 df['列名'].mean() 也是标量
                        if re.match(rf'^\s*{re.escape(data_var)}\[', rhs) and \
                           re.search(r'\.(mean|sum|count|median|std|min|max)\s*\(\s*\)$', rhs):
                            is_scalar = True
                        # df[df["部门"]=="技术部"]["工资"].mean() 也是标量
                        if re.search(r'\.(mean|sum|count|median|std|min|max)\s*\(\s*\)$', rhs):
                            # 检查是否有 groupby（有的话结果是 Series/DataFrame，不是标量）
                            if '.groupby(' not in rhs:
                                is_scalar = True

                        if is_scalar:
                            skip_save = True
                            logger.info(f"修正16: 检测到标量结果 ({last_result_var})，跳过保存")
                        else:
                            save_var = last_result_var
                            logger.info(f"修正16: 使用结果变量 '{save_var}' 而非原始 df")

                if not skip_save:
                    save_code = f"""
# [自动补充] 将处理结果保存到原文件新sheet
save_status, save_path, save_msg = {save_engine_var}.save_df_to_excel({save_var}, "{file_path}", sheet_name="处理结果", force_new=False)
if save_status == "success":
    print(f"结果已保存到: {{save_path}} (工作表: 处理结果)")
else:
    print(f"保存失败: {{save_msg}}")
"""
                    code_to_exec = code_to_exec.rstrip() + '\n' + save_code
                    logger.info(f"修正16: 自动补充 save_df_to_excel 写回操作 (变量: {save_var})")
                else:
                    logger.info("修正16: 标量结果已 print，无需保存到文件")

    # [安全网] 检测到代码中有 DataFrame 创建但没有任何保存操作 → 自动补充保存
    # 场景：修正8m残留清理等步骤误删了 df.to_excel() / engine.save_df_to_excel()
    has_dataframe = bool(re.search(r'\b(?:df|result_df|table_df|data_df|output_df)\s*=\s*(?:pd\.|pandas\.)?DataFrame\s*\(', code_to_exec))
    has_save_op = any(op in code_to_exec for op in (
        '.to_excel(', '.to_csv(', 'save_df_to_excel(',
        'engine.save_data(', 'engine.write_data(',
        '.save(', '.write('
    ))
    # 提取输出路径变量（从指令中或代码中的赋值）
    output_var = None
    for var_name in ['output_excel_path', 'output_path', 'output_file', 'excel_path',
                     'save_path', 'result_path', 'out_path']:
        if re.search(rf'^\s*{re.escape(var_name)}\s*=', code_to_exec, re.MULTILINE):
            output_var = var_name
            break

    if has_dataframe and not has_save_op and output_var:
        save_engine_var = 'excel_engine' if 'excel_engine' in code_to_exec else 'engine'
        save_safety_code = f"""
# [安全网] 自动补充保存操作（原始保存调用可能被误删）
{save_engine_var}.save_df_to_excel(df, {output_var}, index=False)
print(f"结果已保存到 {{{output_var}}}")
"""
        code_to_exec = code_to_exec.rstrip() + '\n' + save_safety_code
        logger.info(f"安全网: 检测到DataFrame但无保存操作，自动补充 save_df_to_excel(df, {output_var})")

    # [最终语法安全网] 所有修正完成后做语法验证，修复可能的缩进混乱
    # 场景：模型生成函数定义风格代码时，8m残留清理/15d pass插入可能跨函数边界导致缩进错误
    def _fix_syntax_final(code_text):
        current = code_text
        try:
            compile(current, '<stage0>', 'exec')
            return current, "OK"
        except SyntaxError:
            pass
        # 阶段1：只保留控制流后的pass，删除孤立pass
        lines = current.split('\n')
        stage1 = []
        for line in lines:
            s = line.strip()
            if s != 'pass':
                stage1.append(line)
            elif stage1 and re.match(r'^(if|elif|else|for|while|try|except|def|class|with)\b.*:\s*$', stage1[-1].strip()):
                stage1.append(line)
        current = '\n'.join(stage1)
        try:
            compile(current, '<stage1>', 'exec')
            return current, "孤立pass清理"
        except SyntaxError:
            pass
        # 阶段2：函数体内丢弃超缩进行（跨边界误插）
        lines = current.split('\n')
        stage2 = []
        func_base = -1
        func_body_ind = -1
        ctrl_flow_ends_with_colon = re.compile(r'^(if|elif|else|for|while|try|except|with)\b.*:\s*$')
        
        for i, line in enumerate(lines):
            s = line.strip()
            if not s:
                stage2.append(line); continue
            ci = len(line) - len(line.lstrip())
            # 检测 def/class → 记录函数基准缩进
            if re.match(r'^(def|class)\s+\w+\s*\(', s) and s.endswith(':'):
                func_base = ci
                func_body_ind = ci + 4
                stage2.append(line); continue
            # 缩进回到函数定义层以下 → 退出函数体
            if func_base >= 0 and ci <= func_base:
                func_base = -1; func_body_ind = -1
            # 在函数体内：检查是否是异常超缩进的孤立行
            if func_body_ind > 0 and ci > func_body_ind:
                # 查找前一个非空行
                prev_line = None
                for p in reversed(stage2):
                    ps = p.strip()
                    if ps:
                        prev_line = ps; break
                # 如果前一行不是以:结尾的控制流语句 → 可能是跨边界误插行
                if prev_line and not ctrl_flow_ends_with_colon.match(prev_line):
                    # 进一步确认：这行是pass或看起来像残留物
                    if s == 'pass' or (prev_line.endswith(':') and not ctrl_flow_ends_with_colon.match(prev_line)):
                        continue
            stage2.append(line)
        current = '\n'.join(stage2)
        try:
            compile(current, '<stage2>', 'exec')
            return current, "函数缩进归一"
        except SyntaxError:
            pass
        # 阶段3：激进 - 删全部空行+pass
        agg = '\n'.join(l for l in current.split('\n') if l.strip() not in ('', 'pass'))
        try:
            compile(agg, '<stage3>', 'exec')
            return agg, "激进清理"
        except SyntaxError:
            pass
        # 阶段4：补全缺body的else/except
        lines = agg.split('\n'); out = []
        for i, line in enumerate(lines):
            out.append(line)
            s = line.strip()
            if re.match(r'^(else|except|finally)\b.*:\s*$', s):
                ind = len(line) - len(line.lstrip())
                nxt = None
                for j in range(i+1, min(i+5, len(lines))):
                    ns = lines[j].strip()
                    if ns: nxt = len(lines[j]) - len(lines[j].lstrip()); break
                if nxt is None or nxt <= ind:
                    out.append(' '*(ind+4) + 'pass')
        final = '\n'.join(out)
        try:
            compile(final, '<stage4>', 'exec')
            return final, "补全控制块"
        except SyntaxError:
            return None, None

    try:
        compile(code_to_exec, '<final_check>', 'exec')
    except SyntaxError:
        fixed, method = _fix_syntax_final(code_to_exec)
        if fixed:
            code_to_exec = fixed
            logger.info(f"最终语法安全网: 已通过 [{method}] 修复")
        else:
            logger.warning("最终语法安全网: 无法自动修复")

    return code_to_exec



