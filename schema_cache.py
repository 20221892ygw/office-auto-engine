"""
文件元数据索引模块
用 SQLite 缓存 Office 文件的结构信息（工作表名、列名、行数等），
在代码生成时注入 Prompt，让 LLM 不再猜测列名/表名。

核心原理：
  用户首次处理某文件 → 自动提取 schema → 存入 SQLite
  用户再次处理同一文件 → 命中缓存 → 直接注入 Prompt（跳过读取）
  文件被修改 → 通过 mtime 检测 → 自动刷新缓存

普适性保证：
  - 任何 .xlsx/.docx/.pptx 文件都能自动索引
  - 新文件首次命中未命中，自动建立索引
  - 文件变更自动刷新，无需手动干预
"""
import os
import json
import sqlite3
import time
import hashlib
from typing import Optional, Dict, List, Any, Tuple
from .common_utils import logging

logger = logging.getLogger(__name__)


class SchemaCache:
    """
    文件元数据索引缓存
    
    数据库结构（SQLite，单文件 office_schema.db）：
    
    file_schema 表：
      - file_path TEXT PRIMARY KEY    文件绝对路径（规范化后）
      - file_hash TEXT                文件内容哈希（快速变更检测）
      - file_type TEXT                'excel' / 'word' / 'ppt'
      - schema_json TEXT              JSON: 文件结构信息
      - last_modified REAL            文件最后修改时间戳
      - cached_at REAL                缓存写入时间戳
      - hit_count INTEGER DEFAULT 0   命中次数（用于 LRU 清理）
    """

    def __init__(self, db_path: Optional[str] = None):
        """
        :param db_path: SQLite 数据库路径，默认在项目目录下
        """
        if db_path is None:
            # 默认存放在项目根目录下
            project_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            db_path = os.path.join(project_dir, "office_schema.db")
        
        self.db_path = db_path
        self._conn = sqlite3.connect(db_path, check_same_thread=False)
        self._conn.execute("PRAGMA journal_mode=WAL")  # 并发安全
        self._init_db()
        logger.debug(f"SchemaCache 初始化完成, db={db_path}")

    def _init_db(self):
        """创建/验证数据库表结构"""
        self._conn.executescript("""
            CREATE TABLE IF NOT EXISTS file_schema (
                file_path     TEXT PRIMARY KEY,
                file_hash     TEXT,
                file_type     TEXT NOT NULL,
                schema_json   TEXT NOT NULL,
                last_modified REAL NOT NULL,
                cached_at     REAL NOT NULL,
                hit_count     INTEGER DEFAULT 0
            );
            CREATE INDEX IF NOT EXISTS idx_file_type ON file_schema(file_type);
        """)
        self._conn.commit()

    # ======================== 公共接口 ========================

    def get_schema(self, file_path: str) -> Optional[Dict[str, Any]]:
        """
        获取文件的 schema 信息。如果缓存有效则直接返回，否则重新提取。
        
        :param file_path: 文件绝对路径
        :return: schema 字典，包含:
                 - file_type: 'excel' / 'word' / 'ppt'
                 - sheets / headings / slides: 具体结构
                 - row_count / paragraph_count: 数据量信息
                 如果文件无法读取，返回 None
        """
        # 规范化路径（统一用正斜杠）
        norm_path = os.path.normpath(file_path).replace('\\', '/')
        
        if not os.path.isfile(norm_path):
            logger.debug(f"文件不存在: {norm_path}")
            return None
        
        ext = os.path.splitext(norm_path)[1].lower()
        if ext not in ('.xlsx', '.xls', '.docx', '.doc', '.pptx', '.ppt'):
            logger.debug(f"不支持的文件类型: {ext}")
            return None

        # 尝试从缓存读取
        current_mtime = os.path.getmtime(norm_path)
        current_hash = self._quick_hash(norm_path)
        
        cached = self._get_from_db(norm_path)
        if cached and cached['file_hash'] == current_hash:
            # 缓存命中
            self._increment_hit(norm_path)
            schema = json.loads(cached['schema_json'])
            logger.debug(f"Schema缓存命中: {os.path.basename(norm_path)}")
            return schema
        
        # 缓存未命中或已过期，重新提取
        logger.debug(f"缓存未命中/已过期，重新提取: {os.path.basename(norm_path)}")
        schema = self._extract_schema(norm_path, ext)
        
        if schema:
            # 存入缓存
            self._save_to_db(norm_path, current_hash, schema['file_type'],
                           json.dumps(schema, ensure_ascii=False), current_mtime)
            logger.info(f"Schema 已缓存: {os.path.basename(norm_path)} "
                       f"({schema['file_type']}, hit_count=0)")
        
        return schema

    def get_schema_prompt_text(self, file_path: str) -> str:
        """
        生成适合注入到代码生成 Prompt 的 schema 描述文本。
        如果没有缓存信息，返回空字符串。
        
        :param file_path: 文件路径
        :return: 可直接拼接到 Prompt 的文本，如：
                 "【文件结构】\n工作表: ['销售明细', '部门汇总']\n'销售明细'列名: [月份, 部门, 销售额]\n行数: 300"
        """
        schema = self.get_schema(file_path)
        if not schema:
            return ""
        
        lines = []
        file_type = schema.get('file_type', '')
        
        if file_type == 'excel':
            lines.append("【已知文件结构】（请直接使用以下列名，不要猜测）")
            sheets = schema.get('sheets', {})
            sheet_names = list(sheets.keys())
            if sheet_names:
                lines.append(f"工作表: {json.dumps(sheet_names, ensure_ascii=False)}")
                for sheet_name, info in sheets.items():
                    cols = info.get('columns', [])
                    rows = info.get('row_count', '?')
                    lines.append(f"'{sheet_name}' 列名: {json.dumps(cols, ensure_ascii=False)} ({rows}行)")
        
        elif file_type == 'word':
            lines.append("【已知文档结构】")
            headings = schema.get('headings', [])
            if headings:
                lines.append(f"章节标题: {json.dumps(headings, ensure_ascii=False)}")
            paras = schema.get('paragraph_count', '?')
            tables = schema.get('table_count', 0)
            lines.append(f"段落数: {paras}, 表格数: {tables}")
        
        elif file_type == 'ppt':
            lines.append("【已知PPT结构】")
            slides = schema.get('slides', [])
            if slides:
                lines.append(f"幻灯片概要: {json.dumps(slides, ensure_ascii=False)}")
        
        return '\n'.join(lines)

    def invalidate(self, file_path: str):
        """
        手动清除指定文件的缓存（当用户明确知道文件已修改时调用）
        :param file_path: 文件路径
        """
        norm_path = os.path.normpath(file_path).replace('\\', '/')
        self._conn.execute("DELETE FROM file_schema WHERE file_path = ?", (norm_path,))
        self._conn.commit()
        logger.debug(f"已清除缓存: {norm_path}")

    def clear_all(self):
        """清除所有缓存（主要用于测试）"""
        self._conn.execute("DELETE FROM file_schema")
        self._conn.commit()
        logger.debug("已清除所有 Schema 缓存")

    def close(self):
        """关闭数据库连接"""
        try:
            self._conn.close()
        except:
            pass

    # ======================== 内部方法 ========================

    def _quick_hash(self, file_path: str) -> str:
        """
        快速文件哈希（只读取文件头部+尾部+大小，不全量读取）
        用于检测文件是否变更，比全量 MD5 快 10 倍以上
        
        对大文件友好：只读取前 4KB + 后 4KB + 文件大小
        """
        try:
            file_size = os.path.getsize(file_path)
            h = hashlib.md5()
            h.update(str(file_size).encode())  # 文件大小
            
            with open(file_path, 'rb') as f:
                # 头部 4KB
                head = f.read(4096)
                h.update(head)
                
                # 尾部 4KB
                if file_size > 8192:
                    f.seek(-4096, 2)
                    tail = f.read(4096)
                    h.update(tail)
            
            return h.hexdigest()
        except Exception as e:
            logger.warning(f"计算文件哈希失败: {e}")
            return ""

    def _extract_schema(self, file_path: str, ext: str) -> Optional[Dict]:
        """
        从文件中提取结构信息
        
        :param file_path: 文件路径
        :param ext: 文件扩展名（小写）
        :return: schema 字典
        """
        try:
            if ext in ('.xlsx', '.xls'):
                return self._extract_excel_schema(file_path)
            elif ext in ('.docx', '.doc'):
                return self._extract_word_schema(file_path)
            elif ext in ('.pptx', '.ppt'):
                return self._extract_ppt_schema(file_path)
        except Exception as e:
            logger.warning(f"提取 schema 失败 ({file_path}): {e}")
            return None

    def _extract_excel_schema(self, file_path: str) -> Dict:
        """提取 Excel 文件结构"""
        import pandas as pd
        
        schema = {'file_type': 'excel', 'sheets': {}}
        
        # 获取所有工作表名
        xl = pd.ExcelFile(file_path, engine='openpyxl')
        sheet_names = xl.sheet_names
        
        for sheet_name in sheet_names:
            try:
                # 只读取前几行获取列名，不加载全部数据
                df_sample = pd.read_excel(
                    file_path, sheet_name=sheet_name,
                    engine='openpyxl', nrows=0
                )
                columns = [str(c) for c in df_sample.columns.tolist()]
                
                # 读取行数（不加载全部数据）
                full_df = pd.read_excel(
                    file_path, sheet_name=sheet_name,
                    engine='openpyxl', usecols=[]
                )
                row_count = len(full_df)
                del full_df
                
                schema['sheets'][sheet_name] = {
                    'columns': columns,
                    'row_count': row_count
                }
            except Exception as e:
                logger.debug(f"读取工作表 '{sheet_name}' 失败: {e}")
                schema['sheets'][sheet_name] = {'columns': [], 'row_count': -1}
        
        xl.close()
        return schema

    def _extract_word_schema(self, file_path: str) -> Dict:
        """提取 Word 文档结构"""
        from docx import Document
        
        schema = {'file_type': 'word'}
        doc = Document(file_path)
        
        # 提取标题（heading 样式的段落）
        headings = []
        for para in doc.paragraphs:
            style_name = para.style.name if para.style else ''
            if 'Heading' in style_name or 'heading' in style_name:
                text = para.text.strip()
                if text:
                    headings.append(text)
            # 也收集看起来像标题的段落（中文数字编号开头）
            text = para.text.strip()
            if text and len(text) < 50:
                import re
                if re.match(r'^[一二三四五六七八九十\d]+[、.．]', text):
                    if text not in headings:
                        headings.append(text)
        
        schema['headings'] = headings[:30]  # 最多保留30个标题
        schema['paragraph_count'] = len(doc.paragraphs)
        schema['table_count'] = len(doc.tables)
        
        return schema

    def _extract_ppt_schema(self, file_path: str) -> Dict:
        """提取 PPT 文件结构"""
        from pptx import Presentation
        
        schema = {'file_type': 'ppt'}
        prs = Presentation(file_path)
        
        slides = []
        for i, slide in enumerate(prs.slides, 1):
            # 提取每张幻灯片的文本摘要（前50个字符）
            texts = []
            for shape in slide.shapes:
                if hasattr(shape, "text") and shape.text.strip():
                    texts.append(shape.text.strip())
            
            slide_summary = ' '.join(texts)[:60] if texts else '(无文本内容)'
            slides.append(f"第{i}页: {slide_summary}")
        
        schema['slides'] = slides[:50]  # 最多保留50页概要
        schema['slide_count'] = len(prs.slides)
        
        return schema

    # ======================== 数据库操作 ========================

    def _get_from_db(self, norm_path: str) -> Optional[Dict]:
        """从数据库读取缓存"""
        try:
            cursor = self._conn.execute(
                "SELECT file_hash, file_type, schema_json, last_modified, hit_count "
                "FROM file_schema WHERE file_path = ?",
                (norm_path,)
            )
            row = cursor.fetchone()
            if row:
                return {
                    'file_hash': row[0],
                    'file_type': row[1],
                    'schema_json': row[2],
                    'last_modified': row[3],
                    'hit_count': row[4]
                }
        except Exception as e:
            logger.warning(f"读取缓存失败: {e}")
        return None

    def _save_to_db(self, norm_path: str, file_hash: str, file_type: str,
                    schema_json: str, mtime: float):
        """写入/更新缓存"""
        try:
            self._conn.execute("""
                INSERT OR REPLACE INTO file_schema 
                (file_path, file_hash, file_type, schema_json, last_modified, cached_at, hit_count)
                VALUES (?, ?, ?, ?, ?, ?, 0)
            """, (norm_path, file_hash, file_type, schema_json, mtime, time.time()))
            self._conn.commit()
        except Exception as e:
            logger.warning(f"写入缓存失败: {e}")

    def _increment_hit(self, norm_path: str):
        """增加命中计数"""
        try:
            self._conn.execute(
                "UPDATE file_schema SET hit_count = hit_count + 1 WHERE file_path = ?",
                (norm_path,)
            )
            self._conn.commit()
        except Exception as e:
            logger.warning(f"更新命中计数失败: {e}")

    def __del__(self):
        self.close()
