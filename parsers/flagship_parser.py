"""
旗標出版社專屬解析器
- Excel: HTML格式的.xls (Big5編碼)
- Word: HTML格式的.doc (Big5編碼)
"""
from typing import Dict
import chardet
from bs4 import BeautifulSoup
import pandas as pd


class FlagshipExcelParser:
    """旗標 Excel 解析器 (HTML格式)"""
    
    def __init__(self, publisher_config: Dict):
        self.config = publisher_config
        self.encoding = publisher_config.get('encoding', 'Big5')
        self.fields = publisher_config.get('fields', {})
    
    def parse(self, file_path: str) -> Dict:
        """解析旗標的HTML格式Excel檔案"""
        try:
            # 偵測編碼
            with open(file_path, 'rb') as f:
                raw_data = f.read()
                detected = chardet.detect(raw_data)
                encoding = detected['encoding'] or self.encoding
            
            # 讀取HTML內容
            with open(file_path, 'r', encoding=encoding, errors='ignore') as f:
                html_content = f.read()
            
            # 解析HTML
            soup = BeautifulSoup(html_content, 'html.parser')
            tables = soup.find_all('table')
            
            if not tables:
                return {}
            
            # 找最大的表格
            main_table = max(tables, key=lambda t: len(t.find_all('tr')))
            rows = main_table.find_all('tr')
            
            # 提取資料
            book_data = {}
            
            # 遍歷每一行
            for row in rows:
                cells = row.find_all(['td', 'th'])
                for cell in cells:
                    cell_text = cell.get_text(strip=True)
                    if not cell_text:
                        continue
                    
                    # 書號
                    if '書號' in cell_text or '�Ѹ�' in cell_text:
                        # 從cell_text中提取數字部分，如 "【　書號　】F5027" -> "F5027"
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text:
                            book_data['book_number'] = value
                    
                    # 書名
                    elif '書名' in cell_text or '�ѦW' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text and len(value) > 2:
                            book_data['title'] = value
                    
                    # 作者
                    elif '作者' in cell_text or '�̪�' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text:
                            book_data['author'] = value
                    
                    # 定價
                    elif '定價' in cell_text or '�w��' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text:
                            book_data['price'] = value
                    
                    # 頁數
                    elif '頁數' in cell_text or '���' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text and value.replace(',', '').isdigit():
                            book_data['pages'] = value
                    
                    # 裝訂
                    elif '裝訂' in cell_text or '�˭q' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text:
                            book_data['binding'] = value
                    
                    # 開本
                    elif '開本' in cell_text or '�ؤo' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text:
                            book_data['size'] = value
                    
                    # ISBN (包含全形ＩＳＢＮ)
                    elif 'ISBN' in cell_text or 'ＩＳＢＮ' in cell_text or '�ע�Тܡ' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        # 清理ISBN格式
                        clean_isbn = value.replace('-', '').replace(' ', '')
                        if clean_isbn.isdigit() and len(clean_isbn) >= 10:
                            book_data['isbn'] = clean_isbn
                    
                    # 出版日期
                    elif '出版日' in cell_text or '�X��' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text and ('/' in value or '-' in value):
                            book_data['publish_date'] = value
                    
                    # 類別(一)
                    elif '類別(一)' in cell_text or '���O(�@)' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text and '>' in value:
                            book_data['category_1'] = value
                    
                    # 類別(二)
                    elif '類別(二)' in cell_text or '���O(�G)' in cell_text:
                        value = cell_text.split('】')[-1].strip()
                        if value and value != cell_text and '>' in value:
                            book_data['category_2'] = value
                    
                    # 出版社 (From...公司名稱格式)
                    elif cell_text.startswith('From') and ':' in cell_text:
                        # 處理 "From發行單位:旗標出版股份有限公司" 格式
                        publisher = cell_text.split(':')[-1].strip()
                        # 移除可能的額外空白或符號
                        publisher = publisher.replace('\u3000', '').strip()
                        if publisher and len(publisher) > 2:
                            book_data['publisher'] = publisher
            
            return book_data
            
        except Exception as e:
            print(f"旗標Excel解析錯誤: {e}")
            import traceback
            traceback.print_exc()
            return {}


class FlagshipWordParser:
    """旗標 Word 解析器 (HTML格式)"""
    
    def __init__(self, publisher_config: Dict):
        self.config = publisher_config
        self.encoding = publisher_config.get('encoding', 'Big5')
    
    def parse(self, file_path: str) -> Dict:
        """解析旗標的HTML格式Word檔案"""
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
            print(f"旗標Word解析錯誤: {e}")
            return {}
