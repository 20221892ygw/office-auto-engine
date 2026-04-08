import os
import logging
from typing import Optional, Tuple, Any
from datetime import datetime
# ======================== 新增：性能优化模块 ========================
import gc
import time
from functools import wraps
from typing import Optional, Callable, Any, List, Dict
import threading
from concurrent.futures import ThreadPoolExecutor, ProcessPoolExecutor, as_completed
from queue import Queue

# 配置日志（方便调试和后续系统日志集成）
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s",
    handlers=[logging.FileHandler("office_engine.log"), logging.StreamHandler()]
)

def validate_file_path(file_path: str, supported_extensions: list) -> Tuple[bool, Optional[str]]:
    """
    验证文件路径有效性（存在性 + 格式支持）
    :param file_path: 文件绝对路径
    :param supported_extensions: 支持的文件后缀列表（如 ['.xlsx', '.xls']）
    :return: (是否有效, 错误信息/None)
    """
    try:
        # 检查文件是否存在
        if not os.path.exists(file_path):
            error_msg = f"文件不存在：{file_path}"
            logging.error(error_msg)
            return False, error_msg
        
        # 检查文件格式
        file_ext = os.path.splitext(file_path)[1].lower()
        if file_ext not in supported_extensions:
            error_msg = f"不支持的文件格式：{file_ext}，仅支持 {','.join(supported_extensions)}"
            logging.error(error_msg)
            return False, error_msg
        
        return True, None
    except Exception as e:
        logging.error(f"文件路径验证异常：{str(e)}")
        return False, f"文件路径验证异常：{str(e)}"

def get_output_path(input_path: str, suffix: str = "_processed") -> str:
    """
    生成输出文件路径（避免覆盖原文件）
    :param input_path: 输入文件路径
    :param suffix: 输出文件后缀（默认 "_processed"）
    :return: 新文件路径
    """
    try:
        dir_name = os.path.dirname(input_path)
        file_name = os.path.basename(input_path)
        name_without_ext, ext = os.path.splitext(file_name)
        
        # 添加时间戳确保唯一性
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        output_name = f"{name_without_ext}{suffix}_{timestamp}{ext}"
        
        if dir_name:
            return os.path.join(dir_name, output_name)
        return output_name
    except Exception as e:
        logging.error(f"生成输出路径异常：{str(e)}")
        raise OfficeEngineError(f"生成输出路径失败：{str(e)}")

class OfficeEngineError(Exception):
    """自定义异常类，统一捕获引擎相关错误"""
    def __init__(self, message: str):
        self.message = message
        self.timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        logging.error(f"OfficeEngineError [{self.timestamp}]: {message}")

def write_df_to_new_sheet(file_path: str, df: 'pd.DataFrame', sheet_name: str) -> str:
    """
    将DataFrame写入已有Excel文件的新工作表（不创建新文件）
    如果sheet_name已存在，自动追加编号避免冲突
    :param file_path: 已有的Excel文件路径
    :param df: 要写入的DataFrame
    :param sheet_name: 目标工作表名称
    :return: 实际使用的sheet名称
    """
    try:
        from openpyxl import load_workbook
        import pandas as pd
        
        wb = load_workbook(file_path)
        
        # 如果sheet名已存在，追加编号
        final_name = sheet_name
        counter = 2
        while final_name in wb.sheetnames:
            final_name = f"{sheet_name}_{counter}"
            counter += 1
        
        # 使用openpyxl写入新sheet
        ws = wb.create_sheet(title=final_name)
        
        # 写入表头
        for col_idx, col_name in enumerate(df.columns, 1):
            ws.cell(row=1, column=col_idx, value=col_name)
        
        # 写入数据
        for row_idx, row in enumerate(df.itertuples(index=False), 2):
            for col_idx, value in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx)
                # 处理pandas特殊类型
                if pd.isna(value):
                    cell.value = None
                elif isinstance(value, (pd.Timestamp,)):
                    cell.value = value.to_pydatetime()
                else:
                    cell.value = value
        
        wb.save(file_path)
        wb.close()
        
        logging.info(f"数据已写入 {file_path} 的新工作表 '{final_name}'，共 {len(df)} 行")
        return final_name
    except Exception as e:
        logging.error(f"写入新工作表失败: {e}")
        raise OfficeEngineError(f"写入新工作表失败: {str(e)}")
        super().__init__(self.message)
    
    def to_dict(self) -> dict:
        """将异常信息转换为字典格式，方便上层模块调用"""
        return {
            "status": "error",
            "error_code": type(self).__name__,
            "message": self.message,
            "timestamp": self.timestamp
        }

# ======================== 新增：名称模糊匹配（通用，用于列名/工作表名等） ========================
def find_best_match(target: str, available_names: list) -> tuple:
    """
    在可用名称列表中找到与目标最匹配的名称。
    通用函数，适用于列名匹配、工作表名匹配等场景。

    匹配策略（按优先级）：
    1. 精确匹配（大小写不敏感）
    2. 包含匹配：目标包含于名称，或名称包含于目标（仅当子串更短时）
    3. 去除常见后缀后匹配：如"产品" → "产品名称"、"销售数量" → "数量"
    4. 字符重叠率：共同字符占比 > 60%

    :param target: 模型生成的目标名称（如"产品"、"Sheet1"）
    :param available_names: 实际可用名称列表
    :return: (匹配到的名称, 匹配方式描述) 或 (None, None) 如果无匹配
    """
    if not target or not available_names:
        return None, None

    target_stripped = target.strip()

    # 策略1：精确匹配（大小写不敏感）
    for name in available_names:
        if name.strip().lower() == target_stripped.lower():
            return name, "精确匹配"

    # 策略2：包含匹配（仅当目标比名称短时，允许目标作为名称的子串）
    # 如"产品"→"产品名称"✓，但"部门合计"→"部门"✗
    contains_matches = []
    for name in available_names:
        name_s = name.strip()
        if len(target_stripped) <= len(name_s) and target_stripped in name_s and target_stripped != name_s:
            contains_matches.append((name, f"包含匹配('{target_stripped}'在'{name_s}'中)"))
        elif len(name_s) < len(target_stripped) and name_s in target_stripped and name_s != target_stripped:
            contains_matches.append((name, f"包含匹配('{name_s}'在'{target_stripped}'中)"))

    if len(contains_matches) == 1:
        return contains_matches[0]
    elif len(contains_matches) > 1:
        # 多个匹配时，选择最短的列名（最精确的匹配）
        contains_matches.sort(key=lambda x: len(x[0]))
        return contains_matches[0]

    # 策略3：去除常见后缀/前缀后匹配
    # 常见后缀：名称、编号、代码、金额、数量、合计、总计
    suffixes = ["名称", "编号", "代码", "金额", "合计", "总计", "总额", "小计",
                "数", "额", "量", "值", "率"]
    prefixes = ["总", "净", "平均", "最大", "最小"]

    target_core = target_stripped
    for suffix in suffixes:
        if target_core.endswith(suffix) and len(target_core) > len(suffix):
            target_core = target_core[:-len(suffix)]
            break

    for name in available_names:
        name_s = name.strip()
        name_core = name_s
        for suffix in suffixes:
            if name_core.endswith(suffix) and len(name_core) > len(suffix):
                name_core = name_core[:-len(suffix)]
                break

        if target_core and name_core and target_core == name_core:
            return name, f"后缀匹配('{target_stripped}'→'{name_s}')"

    # 策略4：字符重叠率（共同字符占比）
    target_chars = set(target_stripped)
    best_match = None
    best_score = 0
    for name in available_names:
        name_chars = set(name.strip())
        if not name_chars:
            continue
        intersection = target_chars & name_chars
        # 用 Jaccard 相似度：交集 / 并集
        score = len(intersection) / len(target_chars | name_chars)
        if score > best_score and score >= 0.6:  # 阈值60%
            best_score = score
            best_match = name

    if best_match:
        return best_match, f"相似度匹配({best_score:.0%})"

    return None, None


# 向后兼容别名
find_best_column_match = find_best_match


# ======================== 列名模糊匹配结束 ========================

# ======================== 新增：性能计数器装饰器 ========================
def performance_counter(func: Callable) -> Callable:
    """性能计数器装饰器，记录函数执行时间和内存使用（仅供性能调优使用）"""
    @wraps(func)
    def wrapper(*args, **kwargs):
        start_time = time.time()
        result = func(*args, **kwargs)
        execution_time = time.time() - start_time
        
        # 仅当日志级别为DEBUG时记录详细性能信息
        if logging.getLogger().isEnabledFor(logging.DEBUG):
            logging.debug(f"函数 {func.__name__} 执行时间: {execution_time:.3f}秒")
        
        return result
    return wrapper

# ======================== 新增：文档资源池类 ========================
class DocumentResourcePool:
    """
    文档资源池，复用引擎实例，避免重复初始化开销
    使用对象池模式提高引擎实例的复用率
    """
    _instance = None
    _lock = threading.Lock()
    
    def __new__(cls):
        with cls._lock:
            if cls._instance is None:
                cls._instance = super().__new__(cls)
                cls._instance._pools = {
                    'excel': Queue(),
                    'word': Queue(),
                    'ppt': Queue()
                }
                cls._instance._max_pool_size = 5  # 每个资源池最大容量
                cls._instance._active_instances = {}
        return cls._instance
    
    def get_engine(self, engine_type: str, engine_class):
        """
        从资源池获取引擎实例，如果池中没有则创建新实例
        :param engine_type: 引擎类型 ('excel', 'word', 'ppt')
        :param engine_class: 引擎类
        :return: 引擎实例
        """
        pool = self._pools.get(engine_type)
        if pool and not pool.empty():
            try:
                return pool.get(block=False)
            except:
                pass
        
        # 资源池为空，创建新实例
        instance = engine_class()
        self._active_instances[id(instance)] = (engine_type, instance)
        return instance
    
    def release_engine(self, engine_instance):
        """
        释放引擎实例回资源池，如果池已满则销毁实例
        :param engine_instance: 引擎实例
        """
        instance_id = id(engine_instance)
        if instance_id in self._active_instances:
            engine_type, _ = self._active_instances[instance_id]
            pool = self._pools.get(engine_type)
            
            if pool and pool.qsize() < self._max_pool_size:
                pool.put(engine_instance)  # 放回资源池
            else:
                # 资源池已满，清理实例以释放资源
                if hasattr(engine_instance, 'close'):
                    engine_instance.close()
                del engine_instance
            
            del self._active_instances[instance_id]
    
    def clear_pool(self):
        """清空资源池，释放所有资源"""
        for engine_type, pool in self._pools.items():
            while not pool.empty():
                try:
                    instance = pool.get(block=False)
                    if hasattr(instance, 'close'):
                        instance.close()
                except:
                    pass
        self._active_instances.clear()
        gc.collect()


# ======================== 新增：批量处理管理器 ========================
class BatchProcessor:
    """
    批量文档处理器，支持多线程/多进程处理多个文档
    充分利用多核CPU提升处理效率
    """
    def __init__(self, max_workers: Optional[int] = None, use_multiprocessing: bool = False):
        """
        :param max_workers: 最大工作线程/进程数，默认使用CPU核心数
        :param use_multiprocessing: 是否使用多进程（适用于CPU密集型任务）
        """
        self.max_workers = max_workers or (os.cpu_count() or 4)
        self.use_multiprocessing = use_multiprocessing
    
    def process_files(self, file_paths: List[str], process_func: Callable, 
                     batch_size: int = 10, **kwargs) -> List[Any]:
        """
        批量处理文件，支持分批处理避免内存溢出
        :param file_paths: 文件路径列表
        :param process_func: 处理函数
        :param batch_size: 批处理大小，控制每批处理的文件数量
        :param kwargs: 传递给处理函数的额外参数
        :return: 处理结果列表
        """
        results = []
        
        # 分批处理，避免一次性加载过多文件到内存
        for i in range(0, len(file_paths), batch_size):
            batch = file_paths[i:i + batch_size]
            
            if self.use_multiprocessing:
                batch_results = self._process_multiprocessing(batch, process_func, **kwargs)
            else:
                batch_results = self._process_multithreading(batch, process_func, **kwargs)
            
            results.extend(batch_results)
            
            # 定期清理内存
            if i % (batch_size * 5) == 0:
                gc.collect()
        
        return results
    
    def _process_multithreading(self, file_paths: List[str], process_func: Callable, **kwargs) -> List[Any]:
        """多线程处理文件（适用于I/O密集型任务）"""
        with ThreadPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {executor.submit(process_func, file_path, **kwargs): file_path 
                      for file_path in file_paths}
            
            results = []
            for future in as_completed(futures):
                try:
                    result = future.result(timeout=300)  # 5分钟超时
                    results.append(result)
                except Exception as e:
                    logging.error(f"处理文件失败: {e}")
                    results.append(None)
        
        return results
    
    def _process_multiprocessing(self, file_paths: List[str], process_func: Callable, **kwargs) -> List[Any]:
        """多进程处理文件（适用于CPU密集型任务）"""
        with ProcessPoolExecutor(max_workers=self.max_workers) as executor:
            futures = {executor.submit(process_func, file_path, **kwargs): file_path 
                      for file_path in file_paths}
            
            results = []
            for future in as_completed(futures):
                try:
                    result = future.result(timeout=300)  # 5分钟超时
                    results.append(result)
                except Exception as e:
                    logging.error(f"处理文件失败: {e}")
                    results.append(None)
        
        return results


# ======================== 新增：内存缓存管理器 ========================
class MemoryCache:
    """
    内存缓存管理器，避免频繁读写磁盘
    使用LRU（最近最少使用）策略管理缓存
    """
    def __init__(self, max_size: int = 100):
        """
        :param max_size: 最大缓存条目数，默认100
        """
        self.cache = {}
        self.max_size = max_size
        self._lock = threading.Lock()
        self.access_order = []  # 记录访问顺序，用于LRU替换
    
    def get(self, key: str) -> Optional[Any]:
        """获取缓存值，同时更新访问顺序"""
        with self._lock:
            if key in self.cache:
                # 更新访问顺序（将当前key移到列表末尾）
                if key in self.access_order:
                    self.access_order.remove(key)
                self.access_order.append(key)
                
                cache_item = self.cache[key]
                # 检查是否过期
                if cache_item['expire_time'] < time.time():
                    del self.cache[key]
                    self.access_order.remove(key)
                    return None
                return cache_item['value']
            return None
    
    def set(self, key: str, value: Any, ttl: int = 300) -> None:
        """设置缓存值，ttl表示缓存存活时间（秒）"""
        with self._lock:
            # 如果缓存已满，移除最久未使用的条目（LRU策略）
            if len(self.cache) >= self.max_size and self.access_order:
                oldest_key = self.access_order.pop(0)
                self.cache.pop(oldest_key, None)
            
            self.cache[key] = {
                'value': value,
                'expire_time': time.time() + ttl
            }
            # 更新访问顺序
            if key in self.access_order:
                self.access_order.remove(key)
            self.access_order.append(key)
    
    def clear(self) -> None:
        """清空缓存"""
        with self._lock:
            self.cache.clear()
            self.access_order.clear()


# ======================== 新增：性能配置类 ========================
class PerformanceConfig:
    """
    性能配置类，提供性能优化开关
    可根据不同场景调整优化策略
    """
    def __init__(self):
        self.detailed_logging = True      # 详细日志开关
        self.validation_enabled = True    # 验证开关
        self.caching_enabled = True       # 缓存开关
        self.streaming_enabled = True     # 流式处理开关
        self.vectorization_enabled = True # 向量化开关
    
    def enable_batch_mode(self):
        """启用批处理模式：关闭详细日志和验证以提升性能"""
        self.detailed_logging = False
        self.validation_enabled = False
        logging.getLogger().setLevel(logging.WARNING)
    
    def enable_performance_mode(self):
        """启用性能模式：启用所有优化"""
        self.caching_enabled = True
        self.streaming_enabled = True
        self.vectorization_enabled = True
    
    def disable_performance_mode(self):
        """禁用性能模式：用于调试和兼容性测试"""
        self.caching_enabled = False
        self.streaming_enabled = False
        self.vectorization_enabled = False


# ======================== 新增：全局性能配置实例 ========================
perf_config = PerformanceConfig()

# ======================== 新增：资源清理函数 ========================
def cleanup_resources():
    """清理资源，释放内存，防止内存泄漏"""
    gc.collect()
    
    # 清理资源池
    pool = DocumentResourcePool()
    pool.clear_pool()
    
    if perf_config.detailed_logging:
        logging.info("资源清理完成")
