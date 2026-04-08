"""
Ollama API调用引擎（集成提示词模板）
基于已验证的requests调用逻辑，适配RTX 4060 8G显存环境
"""
import requests
import json
import re
import time
from typing import Optional, Dict, Any, Union
from functools import wraps
import logging

logger = logging.getLogger(__name__)

from .prompt_templates import (
    generate_prompt, add_custom_template, list_all_templates,
    delete_custom_template, PromptTemplateType
)

# 【安全加固】日志级别改为 WARNING，避免 INFO 级别记录完整 prompt/代码等敏感内容
logging.basicConfig(
    level=logging.WARNING,
    format="%(asctime)s - %(levelname)s - %(message)s"
,
    handlers=[
        logging.FileHandler(
"ollama_engine.log", encoding='utf-8'
),
    ]
)
# ======================== 新增：重试装饰器 ========================
def retry_on_failure(max_retries: int = 3, delay: float = 1.0):
    """重试装饰器，在网络请求失败时自动重试"""
    def decorator(func):
        @wraps(func)
        def wrapper(*args, **kwargs):
            for attempt in range(max_retries):
                try:
                    return func(*args, **kwargs)
                except requests.exceptions.RequestException as e:
                    if attempt < max_retries - 1:
                        logger.warning(f"请求失败，{delay}秒后重试 ({attempt+1}/{max_retries}): {e}")
                        time.sleep(delay)
                    else:
                        logger.error(f"请求失败，已达最大重试次数: {e}")
                        raise
                except Exception as e:
                    logger.error(f"调用失败: {e}")
                    raise
            return None
        return wrapper
    return decorator
# ======================== 重试装饰器结束 ========================

class OllamaOfficeEngine:
    """Ollama办公引擎（简化版，直接参考成功调用模式）"""

    def __init__(
        self,
        base_url: str = "http://localhost:11434",
        model: str = "qwen2.5-coder:7b-instruct",
        timeout: int = 600,  # 默认超时10分钟（可自适应调整）
        temperature: float = 0.3,
        max_timeout: int = 1200  # 最大超时20分钟
    ):
        """
        初始化Ollama引擎
        :param base_url: Ollama服务地址
        :param model: 模型名称
        :param timeout: 请求超时时间（秒），可根据指令复杂度自适应增加
        :param temperature: 温度参数
        :param max_timeout: 最大允许超时时间（秒）
        """
        self.base_url = base_url
        self.model = model
        self.base_timeout = timeout  # 基础超时
        self.max_timeout = max_timeout  # 最大超时限制
        self._adaptive_timeout = timeout  # 当前实际使用的超时值（可动态调整）

        # 优化模型参数适配RTX 4060 8G
        self.default_options = {
            "num_ctx": 4096,  # 增加上下文长度，让模型有更多空间生成完整代码
            "temperature": 0.1,  # 降低温度，让模型更遵循指令
            "num_gpu": 1,     # 使用GPU
            "num_thread": 4,  # 减少线程数
            "top_p": 0.9,     # 增加采样精度
            "repeat_penalty": 1.1,  # 减少重复
        }
        # ======================== 模型参数修复结束 ========================
        
        # 服务健康检查
        self._check_service_health()
    
    def _check_service_health(self) -> bool:
        """检查Ollama服务是否可用"""
        try:
            response = requests.get(f"{self.base_url}/api/tags", timeout=5)
            if response.status_code == 200:
                logger.info("Ollama服务运行正常")
                return True
            else:
                logger.warning(f"Ollama服务返回状态码: {response.status_code}")
                return False
        except requests.exceptions.ConnectionError:
            logger.error(f"无法连接到Ollama服务: {self.base_url}")
            logger.error("请确保: 1. Ollama服务已启动 2. deepseek-r1:7b模型已安装")
            return False
        except Exception as e:
            logger.error(f"Ollama服务检查异常: {e}")
            return False
    
    def update_model_params(self, **kwargs):
        """更新模型参数"""
        self.default_options.update(kwargs)
        print(f"模型参数已更新: {kwargs}")
        print(f"当前默认参数: {self.default_options}")
        logger.info(f"模型参数已更新: {kwargs}")
        logger.info(f"当前默认参数: {self.default_options}")
    
    
    # ======================== 修复：简化API调用方法 ========================
    @retry_on_failure(max_retries=2, delay=2.0)
    def _call_ollama_core(self, prompt: str, stream: bool = False, **options) -> Optional[str]:
        """
        调用Ollama API核心方法（增强版：自适应超时+进度反馈）
        返回完整的响应文本
        """
        # ===== 自适应超时机制 =====
        prompt_len = len(prompt)
        if prompt_len > 3000:  # 长指令（如复杂文档操作）
            self._adaptive_timeout = min(
                int(self.base_timeout * (1.0 + (prompt_len - 3000) / 2000)),
                self.max_timeout
            )
            logger.info(f"检测到长指令({prompt_len}字符)，自适应超时: {self._adaptive_timeout}秒")
        else:
            self._adaptive_timeout = self.base_timeout

        # 合并参数
        final_options = {**self.default_options, **options}

        # 构建请求数据
        request_data = {
            "model": self.model,
            "prompt": prompt,
            "stream": stream,
            "options": final_options
        }

        api_url = f"{self.base_url}/api/generate"

        try:
            # 【安全加固】降级为 debug，避免日志记录完整请求参数
            logger.debug(f"调用Ollama API: {api_url}, model={self.model}, prompt_length={len(prompt)}")
            logger.debug(f"请求数据: {json.dumps(request_data, ensure_ascii=False, indent=2)[:200]}...")

            start_time = time.time()

            # ===== 用户反馈：开始请求 =====
            print(f"\n[模型] 正在调用 Ollama ({self.model})...", flush=True)
            print(f"[模型] 超时设置: {int(self._adaptive_timeout // 60)}分{int(self._adaptive_timeout % 60)}秒", flush=True)

            response = requests.post(
                url=api_url,
                json=request_data,
                timeout=self._adaptive_timeout,
                stream=stream
            )

            response_time = time.time() - start_time
            logger.debug(f"API调用耗时: {response_time:.2f}秒")
            print(f"[模型] 响应完成！耗时: {response_time:.1f}秒", flush=True)

            # 检查响应状态
            if response.status_code != 200:
                logger.error(f"Ollama API返回错误状态码: {response.status_code}")
                logger.error(f"响应内容: {response.text[:200]}")
                return None

            if stream:
                # 流式输出：逐行解析JSON响应（带进度反馈）
                full_response = []
                chunk_count = 0
                last_feedback_time = start_time

                for line in response.iter_lines(decode_unicode=True):
                    if line:
                        try:
                            data = json.loads(line)
                            if "response" in data:
                                full_response.append(data["response"])
                                chunk_count += 1

                                # 每10秒输出一次进度
                                current_time = time.time()
                                if current_time - last_feedback_time >= 10:
                                    elapsed = current_time - start_time
                                    print(f"[模型] 生成中... 已耗时 {elapsed:.0f}秒 (收到{chunk_count}块数据)", flush=True)
                                    last_feedback_time = current_time

                            if data.get("done", False):
                                break
                        except json.JSONDecodeError as e:
                            logger.warning(f"流式输出JSON解析错误: {e}，跳过此行")
                            continue
                result = "".join(full_response)
            else:
                # 非流式输出：直接解析JSON
                data = response.json()
                result = data.get("response", "")

            # 清理结果
            if result:
                result = result.strip()
                logger.debug(f"收到响应长度: {len(result)}字符")
                logger.debug(f"响应预览: {result[:100]}...")

            return result

        except requests.exceptions.Timeout:
            elapsed = time.time() - start_time
            logger.error(f"请求超时: 超过{self._adaptive_timeout}秒 (实际已等待{elapsed:.1f}秒)")
            print(f"\n[超时] 模型响应超时（{elapsed:.0f}/{self._adaptive_timeout}秒）", flush=True)
            print("[建议] 可能原因:", flush=True)
            print("       1. 指令过于复杂，尝试拆分成多个简单指令", flush=True)
            print("       2. 显存不足(OOM)，检查GPU占用率", flush=True)
            print("       3. 使用更小的模型(如 qwen2.5-coder:3b)", flush=True)
            print("       4. 重启Ollama服务释放显存缓存", flush=True)
            return None
        except requests.exceptions.ConnectionError:
            logger.error(f"连接失败: 无法连接到 {api_url}")
            print("\n[错误] 无法连接到Ollama服务", flush=True)
            print("[建议] 请检查: ollama serve 是否正在运行?", flush=True)
            return None
        except json.JSONDecodeError as e:
            logger.error(f"JSON解析错误: {e}")
            logger.error(f"响应内容: {response.text[:500]}")
            return None
        except Exception as e:
            logger.error(f"调用Ollama API异常: {e}")
            return None
    # ======================== API调用方法修复结束 ========================
    # ======================== 新增：对外暴露的call_ollama方法 ========================
    def call_ollama(self, prompt: str, stream: bool = False, **options) -> Optional[str]:
        """
        对外暴露的Ollama调用方法
        :param prompt: 提示词
        :param stream: 是否流式输出
        :param options: 模型参数
        :return: 模型响应
        """
        return self._call_ollama_core(prompt, stream, **options)
    # ======================== 对外方法结束 ========================
    # ======================== 新增：专用任务方法 ========================
    def generate_text(self, prompt: str, max_length: int = 1000) -> Optional[str]:
        """生成文本（通用方法）"""
        options = {"num_predict": max_length}
        return self.call_ollama(prompt, stream=False, **options)
    
    def analyze_data(self, data: str, analysis_type: str = "summary") -> Optional[str]:
        """分析数据"""
        prompt = f"请分析以下数据，进行{analysis_type}:\n\n{data}\n\n分析结果:"
        return self.generate_text(prompt)
    
    def translate_text(self, text: str, target_lang: str = "英文") -> Optional[str]:
        """翻译文本"""
        prompt = f"请将以下文本翻译成{target_lang}:\n\n{text}\n\n翻译结果:"
        return self.generate_text(prompt)
    # ======================== 专用任务方法结束 ========================
    
    def __del__(self):
        """清理资源"""
        pass

    def generate_prompt(self, template_type: str, **kwargs) -> str:
        """
        封装提示词生成方法
        :param template_type: 模板类型
        :param kwargs: 模板参数
        :return: 填充后的提示词
        """
        return generate_prompt(template_type, **kwargs)

    def execute_office_task(
            self,
            template_type: str,
            content: str = "",
            stream: bool = False,
            **kwargs
    ) -> Optional[str]:
        """
        端到端执行办公任务
        :param template_type: 模板类型
        :param content: 核心文档内容
        :param stream: 是否流式输出
        :param kwargs: 模板专属参数
        :return: 任务执行结果
        """
        task_kwargs = {"content": content, **kwargs}
        try:
            prompt = self.generate_prompt(template_type, **task_kwargs)
        except ValueError as e:
            print(f"提示词生成失败: {str(e)}")
            return None

        result = self.call_ollama(prompt, stream)
        return result

    # ========== 快捷方法（简化高频场景调用） ==========
    def excel_data_analyze(self, excel_data: str, analysis_requirement: str, **kwargs) -> Optional[str]:
        """
        Excel数据分析快捷方法
        """
        default_kwargs = {
            "output_requirement": "生成Excel公式+文字分析结论",
            **kwargs
        }
        return self.execute_office_task(
            template_type=PromptTemplateType.EXCEL_DATA_ANALYZE,
            excel_data=excel_data,
            analysis_requirement=analysis_requirement,
            **default_kwargs
        )

    def word_table_generate(self, table_content: str, convert_rule: str, **kwargs) -> Optional[str]:
        """
        Word表格生成/转换快捷方法
        """
        default_kwargs = {
            "output_format": "Markdown表格",
            **kwargs
        }
        return self.execute_office_task(
            template_type=PromptTemplateType.WORD_TABLE_CONVERT,
            table_content=table_content,
            convert_rule=convert_rule,
            **default_kwargs
        )

    def email_write(self, recipient: str, email_subject: str, email_content: str, **kwargs) -> Optional[str]:
        """
        邮件撰写快捷方法
        """
        default_kwargs = {
            "tone": "正式",
            "cc_person": "无",
            "additional_rules": "添加落款和联系方式",
            **kwargs
        }
        return self.execute_office_task(
            template_type=PromptTemplateType.EMAIL_WRITING,
            recipient=recipient,
            email_subject=email_subject,
            email_content=email_content,
            **default_kwargs
        )
    # ========== 模板管理快捷方法 ==========
    def add_custom_template(self, template_type: str, template_content: str, override: bool = False) -> None:
        """新增/覆盖自定义模板"""
        add_custom_template(template_type, template_content, override)

    def list_all_templates(self) -> list:
        """查看所有支持的模板类型"""
        return list_all_templates()

    def delete_custom_template(self, template_type: str) -> bool:
        """删除自定义模板"""
        return delete_custom_template(template_type)

    # ========== 模型参数调整 ==========
    def update_model_params(self, **options) -> None:
        """
        更新模型默认参数（如适配不同模型/硬件）
        :param options: 模型参数（num_ctx/temperature/num_gpu等）
        """
        self.default_options.update(options)
        print(f"模型参数已更新：{options}")
        print(f"当前默认参数：{self.default_options}")
    
    def generate_code(self, user_instruction: str, schema_info: str = "") -> Optional[str]:
        """
        将自然语言指令解析为可执行的Python代码
        :param user_instruction: 用户指令，如"计算Excel文件data.xlsx中A列的总和"
        :param schema_info: 文件结构信息（由SchemaCache提供），会注入到Prompt中
        :return: 生成的Python代码字符串
        """
        # 【2026-04-01 移除few_shot_examples参数】
        # 原因：InstructionCache和FewShotStore已移除，避免缓存污染
        # 使用 CODE_GENERATION 模板类型（简化版，无few-shot示例）
        code_prompt = self.generate_prompt(
            template_type="code_generation",  # 对应新增的模板类型
            user_instruction=user_instruction,
            schema_info=schema_info  # 注入文件结构信息
            # few_shot_examples参数已移除
        )
        generated_code = self.call_ollama(code_prompt, stream=False)
        return generated_code

    def analyze_intent(self, user_instruction: str) -> Optional[Dict[str, str]]:
        """
        分析用户指令意图，检测歧义，决定是否需要向用户澄清
        :param user_instruction: 用户指令
        :return: 解析后的意图字典:
                - ambiguity: "true"/"false"（是否需要澄清）
                - intent: 一句话描述用户意图
                - question: 如果有歧义，要问用户的问题；否则 null
                - suggestion: 如果有歧义，建议的理解方式；否则 null
                 如果分析失败返回 None
        """
        intent_prompt = self.generate_prompt(
            template_type="intent_analysis",
            user_instruction=user_instruction
        )
        response = self.call_ollama(intent_prompt, stream=False)
        if not response:
            return None

        response_text = response.strip()

        # 优先尝试JSON解析
        try:
            # 模型可能输出 ```json ... ``` 包裹，先提取JSON内容
            json_match = re.search(r'\{[\s\S]*\}', response_text)
            if json_match:
                result = json.loads(json_match.group())
                # 标准化 ambiguity 为字符串
                if isinstance(result.get('ambiguity'), bool):
                    result['ambiguity'] = 'true' if result['ambiguity'] else 'false'
                return result
        except (json.JSONDecodeError, KeyError, TypeError) as e:
            logger.warning(f"意图分析JSON解析失败，尝试fallback: {e}")

        # Fallback: 从文本中提取结构化信息
        result = {}
        for line in response_text.split('\n'):
            line = line.strip()
            if not line:
                continue
            # 兼容中英文冒号
            for sep in ['：', ':']:
                if sep in line:
                    key, value = line.split(sep, 1)
                    key = key.strip().strip('"').strip("'")
                    value = value.strip().strip('"').strip("'")
                    # 映射中文key到英文
                    key_map = {
                        '歧义': 'ambiguity', 'ambiguity': 'ambiguity',
                        '意图': 'intent', 'intent': 'intent',
                        '疑问': 'question', 'question': 'question',
                        '建议': 'suggestion', 'suggestion': 'suggestion',
                    }
                    if key in key_map:
                        result[key_map[key]] = value
                    break

        return result if result else None