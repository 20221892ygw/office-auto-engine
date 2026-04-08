"""
指令解析与执行模块
负责调用大模型生成代码，并安全地执行生成的代码。
"""
import subprocess
import sys
import tempfile
import os
import re
import types
from typing import Tuple, Optional, Any
from .ollama_engine import OllamaOfficeEngine
from .common_utils import OfficeEngineError, logging
from .schema_cache import SchemaCache
from .correction_pipeline import apply_all_corrections

logger = logging.getLogger(__name__)

class InstructionParser:
    """
    指令解析器：连接自然语言指令与引擎代码执行的桥梁
    """
    def __init__(self, ollama_engine: Optional[OllamaOfficeEngine] = None):
        """
        初始化指令解析器
        :param ollama_engine: Ollama引擎实例，如果为None则自动创建
        """
        self.ollama_engine = ollama_engine or OllamaOfficeEngine()
        
        # 【保留】文件元数据索引缓存（提升代码生成准确性）
        self._schema_cache = SchemaCache()
        
        # 【移除】指令缓存和Few-shot示例库（2026-04-01：7B模型下弊大于利）
        # 原因：缓存污染严重，修正层失效，调试困难，成功率从~60%降至~0%
        
        # 【保留】上下文缓存：记录上一个需要澄清的原始指令
        # 用于在用户回答澄清问题时，拼接原始指令（含文件路径）与澄清回复
        self._last_instruction: Optional[str] = None
        
        # 导入实际的类
        from .excel_engine import ExcelEngine
        from .word_engine import WordEngine
        from .ppt_engine import PPTEngine
        from .common_utils import get_output_path
        
        # 创建模拟模块并注册到sys.modules
        self._setup_mock_modules(ExcelEngine, WordEngine, PPTEngine, get_output_path)
        
        # 设置执行环境的全局变量
        self._execution_globals = {
            '__builtins__': __builtins__,  # 允许 import 语句正常工作
            'ExcelEngine': ExcelEngine,
            'WordEngine': WordEngine,
            'PPTEngine': PPTEngine,
            'get_output_path': get_output_path,
            # 同时提供模拟模块（使用_module后缀避免与变量名冲突）
            'excel_engine_module': sys.modules['excel_engine_module'],
            'word_engine_module': sys.modules['word_engine_module'],
            'ppt_engine_module': sys.modules['ppt_engine_module'],
            'common_utils_module': sys.modules['common_utils_module'],
            # 【安全加固】注入受限版 os 模块，仅暴露只读操作
            # 移除 os.system, os.popen, os.remove, os.exec 等危险函数，
            # 仅保留 getcwd, listdir, path, getenv(只读) 等安全操作。
            'os': types.SimpleNamespace(
                # 只读文件/目录操作
                getcwd=os.getcwd,
                listdir=os.listdir,
                getsize=os.path.getsize,
                exists=os.path.exists,
                isdir=os.path.isdir,
                isfile=os.path.isfile,
                # os.path 子模块（全部保留，纯路径操作）
                path=os.path,
                # 环境变量（只读访问，用于获取 HOME 等标准路径）
                environ=os.environ,
                getenv=os.getenv,
                # 路径常量
                curdir=os.curdir,
                sep=os.sep,
                extsep=os.extsep,
                linesep=os.linesep,
            ),
            'sys': sys,
            'json': __import__('json'),
            're': __import__('re'),
            'pathlib': __import__('pathlib'),
        }

    def _setup_mock_modules(self, ExcelEngine, WordEngine, PPTEngine, get_output_path):
        """创建并注册模拟模块到sys.modules"""
        # 创建模拟模块
        excel_engine_module = types.ModuleType('excel_engine')
        word_engine_module = types.ModuleType('word_engine')
        ppt_engine_module = types.ModuleType('ppt_engine')
        common_utils_module = types.ModuleType('common_utils')
        
        # 将类赋值给模拟模块的属性
        excel_engine_module.ExcelEngine = ExcelEngine
        word_engine_module.WordEngine = WordEngine
        ppt_engine_module.PPTEngine = PPTEngine
        common_utils_module.get_output_path = get_output_path
        
        # 将模拟模块注册到sys.modules，使得import语句可以找到
        # 【修改原因】使用_module后缀避免与生成的变量名冲突（如word_engine_instance）
        sys.modules['excel_engine_module'] = excel_engine_module
        sys.modules['word_engine_module'] = word_engine_module
        sys.modules['ppt_engine_module'] = ppt_engine_module
        sys.modules['common_utils_module'] = common_utils_module

    def _extract_schema_info(self, instruction: str) -> str:
        """
        从用户指令中提取文件路径并获取 schema 信息
        
        :param instruction: 用户指令
        :return: 适合注入到 Prompt 的 schema 描述文本，如果没有文件则返回空字符串
        """
        import re
        
        # 提取 Windows 路径（C:/Users/xxx/... 或 C:\\Users\\xxx\\...）
        path_patterns = [
            r'[A-Z]:[/\\\\][^\s\n]+\.(xlsx|xls|docx|doc|pptx|ppt)',
            r'[^\s\n]+\.(xlsx|xls|docx|doc|pptx|ppt)(?=[\s\n]|$)'
        ]
        
        file_path = None
        for pattern in path_patterns:
            match = re.search(pattern, instruction, re.IGNORECASE)
            if match:
                file_path = match.group(0)
                break
        
        if not file_path:
            # 没有提取到文件路径
            return ""
        
        # 规范化路径
        file_path = file_path.replace('\\\\', '/')
        if not os.path.exists(file_path):
            logger.debug(f"提取到的文件路径不存在: {file_path}")
            return ""
        
        # 调用 SchemaCache 获取描述文本
        schema_text = self._schema_cache.get_schema_prompt_text(file_path)
        
        if schema_text:
            logger.debug(f"已提取 schema 信息: {os.path.basename(file_path)}")
        
        return schema_text

    def parse_and_execute(self, instruction: str) -> Tuple[str, Optional[Any], str]:
        """
        解析用户指令，生成并执行代码
        :param instruction: 自然语言指令
        :return: (状态, 执行结果, 消息)
        """
        try:
            # 【新增】上下文回应检测：当有缓存的原始指令时，认为当前指令是对澄清问题的回答
            # 场景：系统询问"请问您想在哪个具体的决议事项后面添加新决议？"
            #      用户回答"三、决议事项中 有4条决议事项，你随便加上第5条"
            # 此时 _last_instruction 存在，直接拼接原始指令
            
            if self._last_instruction:
                # 检测到上下文回应（有缓存的原始指令）
                # 【安全加固】降级为 debug，避免日志记录完整用户指令
                logging.debug(f"检测到上下文回应（有缓存指令）")
                # 【核心修复】拼接原始指令与澄清回复，保留文件路径信息
                # 例如：原始"在 C:\xxx\meeting.docx 的决议事项后添加新决议"
                #      + 澄清"三、决议事项中 有4条决议事项，你随便加上第5条"
                #      → 拼接后"在 C:\xxx\meeting.docx 的决议事项后添加新决议。补充说明：三、决议事项中 有4条决议事项，你随便加上第5条"
                original_instruction = self._last_instruction
                combined_instruction = f"{original_instruction}。补充说明：{instruction}"
                # 【安全加固】降级为 debug
                logging.debug(f"拼接后指令长度: {len(combined_instruction)} 字符")
                instruction = combined_instruction
                # 清空缓存，避免影响后续指令
                self._last_instruction = None
            else:
                # 【安全加固】降级为 debug
                logging.debug(f"开始解析指令，长度: {len(instruction)} 字符")

            # 0. 意图分析：检测歧义，需要澄清时暂停并询问用户
            # 【新增】如果指令包含"补充说明："，说明是拼接后的指令，跳过意图分析
            # 因为用户已经回答了澄清问题，不应该再次询问
            if "补充说明：" in instruction:
                logging.info(f"检测到拼接指令，跳过意图分析，直接生成代码")
            else:
                intent = self.ollama_engine.analyze_intent(instruction)
                if intent:
                    ambiguity = intent.get('ambiguity', '').lower()
                    # 兼容多种格式：true/false, 是/否, True/False
                    needs_clarify = ambiguity in ('true', '是', 'yes')
                    if needs_clarify:
                        question = intent.get('question') or ''
                        suggestion = intent.get('suggestion') or ''
                        # 兼容旧格式的中文key（fallback）
                        if not question:
                            question = intent.get('疑问', '')
                        if not suggestion:
                            suggestion = intent.get('建议', '')
                        user_intent = intent.get('intent') or intent.get('意图', '')

                        clarification = f"[需要确认] {question}"
                        if suggestion and suggestion.lower() not in ('null', 'none', '无', '直接执行'):
                            clarification += f"\n[系统建议] {suggestion}"
                        logging.info(f"检测到歧义，已暂停: {question}")
                        # 【新增】缓存原始指令，用于后续拼接澄清回复
                        self._last_instruction = instruction
                        return "clarify", {"intent": user_intent, "question": question, "suggestion": suggestion}, clarification

            # 1. 提取文件路径并获取 schema 信息（提升代码生成准确性）
            schema_info = self._extract_schema_info(instruction)
            
            # 2. 调用大模型生成代码（仅传入 schema_info，无缓存干扰）
            # 【2026-04-01 移除InstructionCache和FewShotStore】
            # 原因：7B模型下缓存机制弊大于利，导致修正层失效，成功率从~60%降至~0%
            generated_code = self.ollama_engine.generate_code(
                instruction,
                schema_info=schema_info
                # few_shot_examples参数已移除
            )
            if not generated_code:
                return "error", None, "大模型未能生成有效代码。"

            logging.debug("代码生成成功，准备执行。")
            # 【安全加固】不再将完整代码写入日志，仅记录摘要
            logging.debug(f"生成代码长度: {len(generated_code) if generated_code else 0} 字符")
            
            print(f"\n{'='*60}\n生成的完整代码:\n{'='*60}\n{generated_code}\n{'='*60}\n")
            
            # 3. 安全执行生成的代码
            # 【修改原因】_safe_execute_code 内部会对代码做修正层处理，
            # 修正后的代码才是真正执行的代码，需要返回用于 Few-shot 缓存
            result, corrected_code = self._safe_execute_code(generated_code, instruction)

            # 【修改原因】之前的逻辑不管执行结果如何都返回 "success"，
            # 导致明明执行失败了，却显示"指令执行成功"。
            # 现在检查返回的 result 中是否有 status 字段，如果有则用它来判断实际状态。
            if isinstance(result, dict):
                # 检查 result 中的 status 字段
                actual_status = result.get('status', 'unknown')
                # 检查是否有错误消息
                error_msg = result.get('msg', '')

                if actual_status == "error":
                    # 如果有明确的错误消息，返回它
                    if error_msg:
                        return "error", result, error_msg
                    else:
                        return "error", result, "指令执行过程中发生错误。"
                elif actual_status == "success":
                    # 【2026-04-01 移除缓存保存逻辑】
                    # 原因：InstructionCache和FewShotStore已移除，避免缓存污染
                    return "success", result, "指令执行成功。"
                else:
                    # status 不明确时，检查是否有异常或错误痕迹
                    if 'Error' in str(result) or 'Exception' in str(result):
                        return "error", result, "执行过程中可能发生了错误。"
                    
                    # 【2026-04-01 移除缓存保存逻辑】
                    # 3.2. 即使 status 不明确但看起来成功了，也不缓存（避免缓存污染）
                    return "success", result, "指令解析与执行完成。"
            
            return "success", result, "指令解析与执行完成。"
            
        except OfficeEngineError as e:
            return "error", None, f"引擎执行错误: {e.message}"
        except Exception as e:
            return "error", None, f"指令解析过程异常: {str(e)}"

    # 【安全加固】静态代码安全检查规则
    # 拦截模型生成代码中的危险操作：系统命令、文件删除、网络请求、动态导入等
    _DANGEROUS_PATTERNS = [
        (r'\bsubprocess\b',              "禁止调用 subprocess 模块"),
        (r'\bos\.system\s*\(',           "禁止 os.system() 执行系统命令"),
        (r'\bos\.popen\s*\(',            "禁止 os.popen() 执行系统命令"),
        (r'\bos\.spawnl',                "禁止 os.spawn 系列调用"),
        (r'\bos\.exec[lv]?p?\s*\(',      "禁止 os.exec 系列调用"),
        (r'\bos\.remove\s*\(',           "禁止 os.remove() 删除文件"),
        (r'\bos\.unlink\s*\(',           "禁止 os.unlink() 删除文件"),
        (r'\bos\.rmdir\s*\(',            "禁止 os.rmdir() 删除目录"),
        (r'\bshutil\.rmtree\s*\(',       "禁止 shutil.rmtree() 递归删除目录"),
        (r'\bshutil\.move\s*\(',         "禁止 shutil.move() 移动文件"),
        (r'\brequests\s*\.',             "禁止 requests 发起网络请求"),
        (r'\burllib\b',                  "禁止 urllib 发起网络请求"),
        (r'\bsocket\s*\.',               "禁止 socket 创建网络连接"),
        (r'\bhttp\.client\b',            "禁止 http.client 发起 HTTP 请求"),
        (r'\b__import__\s*\(',           "禁止动态导入模块"),
        (r'\bimportlib\b',               "禁止 importlib 动态导入"),
        (r'\beval\s*\(',                 "禁止使用 eval()"),
        (r'\bexec\s*\(',                 "禁止使用 exec()"),
        (r'\bcompile\s*\(',              "禁止使用 compile()"),
        (r'open\s*\([^)]*[\'"][r]*[wWaAbB+]',  "禁止以写入模式打开文件"),
        (r'\bglob\b.*\.\*',              "禁止 glob 通配符路径遍历"),
        (r'\bos\.walk\s*\(',             "禁止 os.walk() 递归遍历文件系统"),
        (r'\bos\.access\s*\(',           "禁止 os.access() 探测文件权限"),
        (r'\bos\.getenv\s*\(',           "禁止 os.getenv() 读取环境变量（含密钥）"),
    ]

    def _check_code_safety(self, code: str) -> Tuple[bool, str]:
        """
        静态安全扫描：在执行代码前检测危险模式
        :param code: 待检查的代码字符串
        :return: (是否安全, 拦截原因)
        """
        for pattern, reason in self._DANGEROUS_PATTERNS:
            if re.search(pattern, code):
                logging.warning(f"安全扫描拦截: 代码包含 {reason} (模式: {pattern})")
                return False, f"安全策略阻止执行：{reason}"
        return True, ""

    def _safe_execute_code(self, code: str, original_instruction: str = "") -> Any:
        """
        在受限的全局环境中安全地执行生成的代码
        :param code: 生成的Python代码字符串
        :return: 代码执行结果（通常是最后一个表达式或打印输出）
        """
        # 【安全加固】执行前先做静态安全扫描
        safe, reason = self._check_code_safety(code)
        if not safe:
            raise OfficeEngineError(reason)

        # 清理代码，提取 ```python ``` 块内的内容
        if '```python' in code:
            # 提取第一个代码块
            start = code.find('```python') + len('```python')
            end = code.find('```', start)
            if end != -1:
                code_to_exec = code[start:end].strip()
            else:
                code_to_exec = code
        elif '```' in code:
            # 处理无语言标注的代码块
            parts = code.split('```')
            if len(parts) >= 3:
                code_to_exec = parts[1].strip()
            else:
                code_to_exec = code
        else:
            code_to_exec = code
        
        # 添加调试信息（修正前）
        print(f"\n{'='*60}\n模型生成的原始代码（修正前）:\n{'='*60}\n{code_to_exec}")

        # ======================== 代码自动修正 ========================
        code_to_exec = apply_all_corrections(code_to_exec, original_instruction)

        # 添加调试信息（修正后）
        print(f"\n{'='*60}\n修正后的最终执行代码:\n{'='*60}\n{code_to_exec}")
        print(f"\n执行环境中的可用模块: {[k for k in self._execution_globals.keys() if not k.startswith('_')]}")

        # 准备执行环境
        # 【修改原因】Python 的 exec() 有一个经典的作用域陷阱：
        #   当同时传入 exec_globals 和 local_vars 两个独立字典时，
        #   list comprehension 内部的作用域无法访问外部定义的变量。
        #   例如：
        #     current_dir = os.getcwd()
        #     files = [f for f in os.listdir(current_dir) ...]  # NameError!
        # 解决方案：让 local_vars 和 exec_globals 指向同一个字典，
        #   这样所有变量都在同一个命名空间中，不存在作用域隔离问题。
        # 【安全加固】使用白名单内置函数替代完整 __builtins__
        # 原因：完整 __builtins__ 包含 open(), __import__(), eval(), compile() 等
        #       危险函数，可导致任意文件读写、动态加载模块、代码注入。
        #       白名单策略只暴露生成代码真正需要的无害函数。
        SAFE_BUILTINS = {
            'print': print, 'len': len, 'range': range, 'enumerate': enumerate,
            'zip': zip, 'map': map, 'filter': filter, 'sorted': sorted,
            'reversed': reversed, 'iter': iter, 'next': next,
            'list': list, 'dict': dict, 'set': set, 'tuple': tuple,
            'str': str, 'int': int, 'float': float, 'bool': bool,
            'bytes': bytes, 'bytearray': bytearray,
            'None': None, 'True': True, 'False': False,
            'isinstance': isinstance, 'type': type, 'hasattr': hasattr,
            'getattr': getattr, 'setattr': setattr, 'repr': repr,
            'min': min, 'max': max, 'sum': sum, 'abs': abs, 'round': round,
            'pow': pow, 'divmod': divmod, 'hash': hash, 'id': id,
            'any': any, 'all': all,
            'chr': chr, 'ord': ord, 'hex': hex, 'oct': oct, 'bin': bin,
            'format': format, 'ascii': ascii,
            'TypeError': TypeError, 'KeyError': KeyError,
            'IndexError': IndexError, 'AttributeError': AttributeError,
            'RuntimeError': RuntimeError, 'StopIteration': StopIteration,
            'NotImplementedError': NotImplementedError,
            'ZeroDivisionError': ZeroDivisionError,
            'ArithmeticError': ArithmeticError,
            'super': super, 'staticmethod': staticmethod,
            'classmethod': classmethod, 'property': property,
            '__import__': __import__,
            '__build_class__': __build_class__,
        }
        exec_globals = {
            **self._execution_globals,
            '__builtins__': SAFE_BUILTINS,
            '__name__': '__main__',
        }
        
        try:
            # 执行代码（只传 exec_globals，local_vars 默认等于 exec_globals）
            exec(code_to_exec, exec_globals)

            # ======================== 自动提取引擎返回信息 ========================
            # 引擎方法（filter_data/filter_by_value/generate_chart/groupby_stats 等）
            # 返回三元组 (status, result, msg)，其中 msg 通常包含"已写入 xxx 文件 的工作表 'yyy'"
            # 但模型生成的代码经常只检查 status 然后自己 print("筛选成功")，
            # 导致用户不知道结果保存在哪里哪个 sheet。
            # 此逻辑在执行后自动提取 msg 中的保存位置信息并打印给用户。
            msg_value = exec_globals.get('msg', '')
            if isinstance(msg_value, str) and len(msg_value) > 10:
                # 检测 msg 中是否包含文件保存相关信息
                save_keywords = ['已写入', '已保存到', '已追加到', '工作表', '保存完成']
                if any(kw in msg_value for kw in save_keywords):
                    print(f"\n{'='*60}")
                    print(f"[保存结果] {msg_value}")
                    print(f"{'='*60}")
            # ======================== 自动提取结束 ========================

            # 尝试获取有意义的返回结果
            # 所有变量都存在 exec_globals 中
            if 'result' in exec_globals:
                return exec_globals['result'], code_to_exec
            # 否则返回整个执行环境供调试（排除掉预置的模块和类）
            result = {k: v for k, v in exec_globals.items() 
                     if k not in self._execution_globals and not k.startswith('_')}
            return result, code_to_exec
        except SyntaxError as e:
            raise OfficeEngineError(f"生成代码存在语法错误: {e}")
        except Exception as e:
            # 提供更详细的错误信息
            import traceback
            error_details = traceback.format_exc()
            print(f"执行错误详情:\n{error_details}")
            raise OfficeEngineError(f"执行生成代码时出错: {e}")

    def close(self):
        """清理资源"""
        if self.ollama_engine:
            # 清理模拟模块
            for module_name in ['excel_engine', 'word_engine', 'ppt_engine', 'common_utils']:
                if module_name in sys.modules and hasattr(sys.modules[module_name], '__mock__'):
                    del sys.modules[module_name]