"""
動態解析器基類
根據出版社配置動態解析檔案
"""
import pandas as pd
import chardet
from bs4 import BeautifulSoup
from typing import Dict, Optional
from abc import ABC, abstractmethod


class BaseParser(ABC):
    """解析器基類"""
    
    def __init__(self, publisher_config: Dict):
        self.config = publisher_config
        self.encoding = publisher_config.get('encoding', 'UTF-8')
        self.file_format = publisher_config.get('file_format', 'excel')
        self.fields = publisher_config.get('fields', {})
    
    @abstractmethod
    def parse(self, file_path: str) -> Dict:
        """解析檔案"""
        pass
    
    def detect_encoding(self, file_path: str) -> str:
        """偵測檔案編碼"""
        try:
            with open(file_path, 'rb') as f:
                raw_data = f.read()
                detected = chardet.detect(raw_data)
                return detected['encoding'] or self.encoding
        except:
            return self.encoding


class HTMLExcelParser(BaseParser):
    """HTML 格式的 Excel 解析器（如旗標科技）"""
    
    def parse(self, file_path: str) -> Dict:
        """解析 HTML 格式的 Excel 檔案"""
        try:
            encoding = self.detect_encoding(file_path)
            print(f"使用編碼: {encoding}")
            
            # 讀取 HTML 表格
            dfs = pd.read_html(file_path, encoding=encoding)
            
            if not dfs:
                raise ValueError("無法從檔案中讀取表格")
            
            df = dfs[0]
            book_data = self._extract_from_dataframe(df)
            
            # 轉換為標準欄位名稱
            standardized_data = self._standardize_fields(book_data)
            
            return standardized_data
            
        except Exception as e:
            print(f"解析檔案時發生錯誤: {e}")
            raise
    
    def _extract_from_dataframe(self, df: pd.DataFrame) -> Dict:
        """從 DataFrame 提取資料"""
        data = {}
        
        for idx, row in df.iterrows():
            row_text = str(row[0]) if len(row) > 0 else ""
            
            # 動態匹配欄位
            for field_label in self.fields.keys():
                # 嘗試多種格式匹配
                patterns = [
                    f"【{field_label}】",
                    f"【　{field_label}　】",
                    f"【 {field_label} 】"
                ]
                
                for pattern in patterns:
                    if pattern in row_text:
                        value = row_text.split(pattern)[1].strip() if pattern in row_text else ""
                        if value:
                            data[field_label] = value
                        break
            
            # 特殊處理：ＩＳＢＮ（全形）
            if "【ＩＳＢＮ】" in row_text:
                data['ISBN'] = row_text.split("【ＩＳＢＮ】")[1].strip()
            
            # 特殊處理：類別(一)
            if "【　類別(一)　】" in row_text or "【類別(一)】" in row_text:
                pattern = "【　類別(一)　】" if "【　類別(一)　】" in row_text else "【類別(一)】"
                data['類別'] = row_text.split(pattern)[1].strip()
            
            # 特殊處理供應廠商
            if "From供應廠商:" in row_text:
                data['供應廠商'] = row_text.split("From供應廠商:")[1].strip()
        
        return data
    
    def _standardize_fields(self, data: Dict) -> Dict:
        """將出版社欄位轉換為標準欄位名稱"""
        standardized = {}
        
        for publisher_field, standard_field in self.fields.items():
            if publisher_field in data:
                standardized[standard_field] = data[publisher_field]
        
        # 保留原始資料
        standardized['_raw_data'] = data
        
        return standardized


class StandardExcelParser(BaseParser):
    """標準 Excel 解析器"""
    
    def parse(self, file_path: str) -> Dict:
        """解析標準 Excel 檔案"""
        try:
            # 讀取 Excel
            df = pd.read_excel(file_path)
            
            book_data = {}
            
            # 假設第一行是欄位名稱，第二行開始是資料
            if len(df) > 0:
                first_row = df.iloc[0]
                
                for publisher_field, standard_field in self.fields.items():
                    if publisher_field in df.columns:
                        value = first_row[publisher_field]
                        if pd.notna(value):
                            book_data[standard_field] = str(value)
            
            return book_data
            
        except Exception as e:
            print(f"解析檔案時發生錯誤: {e}")
            raise


class HTMLWordParser:
    """HTML 格式的 Word 解析器（旗標等使用 HTML 格式的 .doc）"""
    
    def __init__(self, encoding: str = 'Big5'):
        self.encoding = encoding
    
    def parse(self, file_path: str) -> Dict:
        """解析 HTML 格式的 Word 檔案"""
        try:
            # 偵測編碼
            with open(file_path, 'rb') as f:
                raw_data = f.read()
                detected = chardet.detect(raw_data)
                encoding = detected['encoding'] or self.encoding
            
            # 讀取 HTML，忽略無法解碼的字元
            with open(file_path, 'r', encoding=encoding, errors='ignore') as f:
                html_content = f.read()
            
            soup = BeautifulSoup(html_content, 'html.parser')
            text = soup.get_text()
            lines = [line.strip() for line in text.split('\n') if line.strip()]
            
            return {
                'description': '\n'.join(lines),
                'full_content': text
            }
            
        except Exception as e:
            print(f"解析 HTML Word 檔案時發生錯誤: {e}")
            return {}


class StandardWordParser:
    """標準 Word 檔案解析器（.docx 格式）"""
    
    def __init__(self, publisher_config: Dict):
        self.config = publisher_config
        self.encoding = publisher_config.get('encoding', 'UTF-8')
        self.fields = publisher_config.get('fields', {})
    
    def parse(self, file_path: str) -> Dict:
        """解析標準 .docx 檔案"""
        try:
            # 嘗試使用 python-docx
            try:
                from docx import Document
                doc = Document(file_path)
                
                # 提取所有段落文字
                paragraphs = [para.text.strip() for para in doc.paragraphs if para.text.strip()]
                full_text = '\n'.join(paragraphs)
                
                # 提取表格資料（如果有）
                book_data = {}
                for table in doc.tables:
                    # 遍歷每一個儲存格，尋找欄位名稱
                    for row in table.rows:
                        cells = [cell.text.strip() for cell in row.cells]
                        
                        # 在整行中尋找所有配置的欄位
                        for cell_idx, cell_text in enumerate(cells):
                            for pub_field, std_field in self.fields.items():
                                # 精確匹配或包含匹配
                                if pub_field == cell_text or pub_field in cell_text:
                                    # 欄位值可能在下一個儲存格
                                    if cell_idx + 1 < len(cells):
                                        field_value = cells[cell_idx + 1]
                                        if field_value and field_value != pub_field and std_field not in book_data:
                                            book_data[std_field] = field_value
                
                # 如果沒有從表格提取到資料，返回完整文字
                if not book_data:
                    return {
                        'description': full_text,
                        'full_content': full_text
                    }
                
                # 如果有提取到資料，合併description
                return {
                    'description': full_text,
                    'full_content': full_text,
                    **book_data
                }
                
            except ImportError:
                print("未安裝 python-docx，嘗試使用文字提取...")
                # 如果沒有 python-docx，嘗試讀取為純文字
                with open(file_path, 'r', encoding=self.encoding, errors='ignore') as f:
                    content = f.read()
                return {
                    'description': content,
                    'full_content': content
                }
                
        except Exception as e:
            print(f"解析標準 Word 檔案時發生錯誤: {e}")
            return {}


class ParserFactory:
    """解析器工廠"""
    
    @staticmethod
    def create_parser(publisher_config: Dict) -> BaseParser:
        """根據配置創建對應的 Excel 解析器"""
        publisher_code = publisher_config.get('code', '')
        file_format = publisher_config.get('file_format', 'excel')
        
        # 優先使用出版社專屬解析器
        if publisher_code == 'flagship':
            from parsers.flagship_parser import FlagshipExcelParser
            return FlagshipExcelParser(publisher_config)
        elif file_format == 'html_xls':
            return HTMLExcelParser(publisher_config)
        elif file_format == 'excel':
            return StandardExcelParser(publisher_config)
        elif file_format == 'word':
            # word 格式只有 Word 檔案，沒有 Excel
            return None
        else:
            raise ValueError(f"不支援的檔案格式: {file_format}")
    
    @staticmethod
    def create_word_parser(publisher_config: Dict):
        """根據配置創建對應的 Word 解析器"""
        publisher_code = publisher_config.get('code', '')
        
        # 使用出版社專屬解析器
        if publisher_code == 'flagship':
            from parsers.flagship_parser import FlagshipWordParser
            return FlagshipWordParser(publisher_config)
        elif publisher_code == 'qianyu':
            from parsers.qianyu_parser import QianyuWordParser
            return QianyuWordParser(publisher_config)
        else:
            # 其他出版社使用通用解析器
            return StandardWordParser(publisher_config)


if __name__ == "__main__":
    # 測試
    from config_manager import ConfigManager
    
    config_manager = ConfigManager()
    
    # 測試旗標科技的解析器
    flagship_config = config_manager.get_publisher('flagship')
    if flagship_config:
        parser = ParserFactory.create_parser(flagship_config)
        
        try:
            result = parser.parse(r'上傳檔案/F5027 (1).xls')
            print("解析結果：")
            for key, value in result.items():
                if key != '_raw_data':
                    print(f"{key}: {value}")
        except Exception as e:
            print(f"測試失敗: {e}")
