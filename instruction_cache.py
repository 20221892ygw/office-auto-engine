"""
指令缓存模块（简化版）

核心思路：
  - 只缓存完全相同的指令（不处理路径变量替换）
  - 命中后直接执行缓存的代码，跳过 LLM 调用
  - 适合场景：用户对同一个文件反复执行相同操作

数据库结构（SQLite，单文件 office_instruction_cache.db）：

instruction_cache 表：
  - instruction_hash TEXT PRIMARY KEY  指令的 MD5 哈希
  - instruction_text TEXT              原始指令文本
  - generated_code TEXT                生成的 Python 代码
  - file_path TEXT                     涉及的文件路径（用于显示）
  - execution_count INTEGER DEFAULT 0  成功执行次数
  - last_executed REAL                 最后执行时间戳
  - avg_duration_ms REAL               平均执行时长（ms）
  - created_at REAL                    缓存创建时间戳
"""
import os
import sqlite3
import time
import hashlib
from typing import Optional, Tuple
from .common_utils import logging

logger = logging.getLogger(__name__)


class InstructionCache:
    """指令缓存管理器"""

    def __init__(self, db_path: Optional[str] = None):
        """
        :param db_path: SQLite 数据库路径，默认在项目目录下
        """
        if db_path is None:
            project_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            db_path = os.path.join(project_dir, "office_instruction_cache.db")
        
        self.db_path = db_path
        self._conn = sqlite3.connect(db_path, check_same_thread=False)
        self._conn.execute("PRAGMA journal_mode=WAL")
        self._init_db()
        logger.debug(f"InstructionCache 初始化完成, db={db_path}")

    def _init_db(self):
        """创建数据库表结构"""
        self._conn.executescript("""
            CREATE TABLE IF NOT EXISTS instruction_cache (
                instruction_hash TEXT PRIMARY KEY,
                instruction_text TEXT NOT NULL,
                generated_code TEXT NOT NULL,
                file_path TEXT,
                execution_count INTEGER DEFAULT 0,
                last_executed REAL,
                avg_duration_ms REAL,
                created_at REAL NOT NULL
            );
            CREATE INDEX IF NOT EXISTS idx_file_path ON instruction_cache(file_path);
            CREATE INDEX IF NOT EXISTS idx_last_executed ON instruction_cache(last_executed);
        """)
        self._conn.commit()

    def get(self, instruction: str) -> Optional[str]:
        """
        获取缓存的代码
        
        :param instruction: 用户指令
        :return: 缓存的 Python 代码，如果没有命中则返回 None
        """
        instruction_hash = self._hash(instruction)
        
        try:
            cursor = self._conn.execute(
                "SELECT generated_code FROM instruction_cache "
                "WHERE instruction_hash = ?",
                (instruction_hash,)
            )
            row = cursor.fetchone()
            
            if row:
                # 更新命中统计
                self._conn.execute(
                    "UPDATE instruction_cache SET execution_count = execution_count + 1, "
                    "last_executed = ? WHERE instruction_hash = ?",
                    (time.time(), instruction_hash)
                )
                self._conn.commit()
                logger.debug(f"指令缓存命中: {instruction[:50]}...")
                return row[0]
        except Exception as e:
            logger.warning(f"读取指令缓存失败: {e}")
        
        return None

    def save(self, instruction: str, generated_code: str, file_path: Optional[str] = None):
        """
        保存指令和生成的代码到缓存
        
        :param instruction: 用户指令
        :param generated_code: 生成的 Python 代码
        :param file_path: 涉及的文件路径（可选）
        """
        instruction_hash = self._hash(instruction)
        
        try:
            self._conn.execute("""
                INSERT OR REPLACE INTO instruction_cache 
                (instruction_hash, instruction_text, generated_code, file_path, 
                 execution_count, last_executed, avg_duration_ms, created_at)
                VALUES (?, ?, ?, ?, 0, NULL, NULL, ?)
            """, (instruction_hash, instruction, generated_code, file_path, time.time()))
            self._conn.commit()
            logger.info(f"指令已缓存: {instruction[:50]}...")
        except Exception as e:
            logger.warning(f"保存指令缓存失败: {e}")

    def get_stats(self) -> Tuple[int, int]:
        """
        获取缓存统计信息
        
        :return: (总缓存条目数, 总命中次数)
        """
        try:
            cursor = self._conn.execute(
                "SELECT COUNT(*), SUM(execution_count) FROM instruction_cache"
            )
            row = cursor.fetchone()
            if row:
                return row[0], row[1] or 0
        except Exception as e:
            logger.warning(f"获取缓存统计失败: {e}")
        return 0, 0

    def clear_all(self):
        """清除所有缓存"""
        self._conn.execute("DELETE FROM instruction_cache")
        self._conn.commit()
        logger.debug("已清除所有指令缓存")

    def close(self):
        """关闭数据库连接"""
        try:
            self._conn.close()
        except:
            pass

    @staticmethod
    def _hash(text: str) -> str:
        """计算文本的 MD5 哈希"""
        return hashlib.md5(text.encode('utf-8')).hexdigest()

    def __del__(self):
        self.close()
