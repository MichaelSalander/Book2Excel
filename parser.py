"""
檔案解析模組
處理出版社提供的 HTML 格式檔案（.xls 和 .doc）
"""
import pandas as pd
import chardet
from bs4 import BeautifulSoup
from typing import Dict, Optional


class PublisherFileParser:
    """解析出版社提供的檔案"""
    
    def __init__(self):
        self.book_data = {}
    
    def detect_encoding(self, file_path: str) -> str:
        """偵測檔案編碼"""
        with open(file_path, 'rb') as f:
            raw_data = f.read()
            detected = chardet.detect(raw_data)
            return detected['encoding']
    
    def parse_excel_file(self, file_path: str) -> Dict:
        """
        解析出版社的 Excel 檔案（實際為 HTML 格式）
        
        Args:
            file_path: Excel 檔案路徑
            
        Returns:
            書籍資訊字典
        """
        try:
            encoding = self.detect_encoding(file_path)
            print(f"偵測到編碼: {encoding}")
            
            # 使用 pandas 讀取 HTML 表格
            dfs = pd.read_html(file_path, encoding=encoding)
            
            if not dfs:
                raise ValueError("無法從檔案中讀取表格")
            
            # 取得第一個表格
            df = dfs[0]
            
            # 提取書籍資訊
            book_info = self._extract_book_info_from_dataframe(df)
            
            return book_info
            
        except Exception as e:
            print(f"解析 Excel 檔案時發生錯誤: {e}")
            raise
    
    def _extract_book_info_from_dataframe(self, df: pd.DataFrame) -> Dict:
        """從 DataFrame 提取書籍資訊"""
        book_info = {}
        
        # 遍歷所有行，提取資料
        for idx, row in df.iterrows():
            row_text = str(row[0]) if len(row) > 0 else ""
            
            # 使用字串匹配提取各欄位
            if "【出版日期】" in row_text:
                book_info['出版日期'] = row_text.split("【出版日期】")[1].strip()
            elif "【　書號　】" in row_text or "【書號】" in row_text:
                book_info['書號'] = row_text.split("】")[1].strip()
            elif "【　書名　】" in row_text or "【書名】" in row_text:
                book_info['書名'] = row_text.split("】")[1].strip()
            elif "【原文書名】" in row_text:
                book_info['原文書名'] = row_text.split("】")[1].strip()
            elif "【　作者　】" in row_text or "【作者】" in row_text:
                book_info['作者'] = row_text.split("】")[1].strip()
            elif "【　定價　】" in row_text or "【定價】" in row_text:
                book_info['定價'] = row_text.split("】")[1].strip()
            elif "【　頁數　】" in row_text or "【頁數】" in row_text:
                book_info['頁數'] = row_text.split("】")[1].strip()
            elif "【　裝訂　】" in row_text or "【裝訂】" in row_text:
                book_info['裝訂'] = row_text.split("】")[1].strip()
            elif "【　尺寸　】" in row_text or "【尺寸】" in row_text:
                book_info['尺寸'] = row_text.split("】")[1].strip()
            elif "【　色彩　】" in row_text or "【色彩】" in row_text:
                book_info['色彩'] = row_text.split("】")[1].strip()
            elif "【　附件　】" in row_text or "【附件】" in row_text:
                book_info['附件'] = row_text.split("】")[1].strip()
            elif "【ＩＳＢＮ】" in row_text or "【ISBN】" in row_text:
                book_info['ISBN'] = row_text.split("】")[1].strip()
            elif "【原印條碼】" in row_text:
                book_info['原印條碼'] = row_text.split("】")[1].strip()
            elif "【CIP碼】" in row_text:
                book_info['CIP碼'] = row_text.split("】")[1].strip()
            elif "【配發等級】" in row_text:
                book_info['配發等級'] = row_text.split("】")[1].strip()
            elif "【　書長　】" in row_text or "【書長】" in row_text:
                book_info['書長'] = row_text.split("】")[1].strip()
            elif "【　書寬　】" in row_text or "【書寬】" in row_text:
                book_info['書寬'] = row_text.split("】")[1].strip()
            elif "【　書厚　】" in row_text or "【書厚】" in row_text:
                book_info['書厚'] = row_text.split("】")[1].strip()
            elif "【　書重　】" in row_text or "【書重】" in row_text:
                book_info['書重'] = row_text.split("】")[1].strip()
            elif "【　類別" in row_text or "【類別" in row_text:
                book_info['類別'] = row_text.split("】")[1].strip()
            elif "From供應廠商:" in row_text:
                book_info['供應廠商'] = row_text.split("From供應廠商:")[1].strip()
        
        return book_info
    
    def parse_word_file(self, file_path: str) -> Dict:
        """
        解析出版社的 Word 檔案（實際為 HTML 格式）
        
        Args:
            file_path: Word 檔案路徑
            
        Returns:
            書籍詳細資訊字典
        """
        try:
            encoding = self.detect_encoding(file_path)
            
            # 讀取 HTML 內容，使用 errors='ignore' 忽略無法解碼的字元
            with open(file_path, 'r', encoding=encoding, errors='ignore') as f:
                html_content = f.read()
            
            soup = BeautifulSoup(html_content, 'html.parser')
            
            # 提取文字內容
            text = soup.get_text()
            lines = [line.strip() for line in text.split('\n') if line.strip()]
            
            # 提取詳細資訊
            word_info = {
                '內容簡介': '',
                '作者簡介': '',
                '目錄': '',
                '序言': ''
            }
            
            # 這裡可以根據實際 Word 檔案的結構進行解析
            # 目前先返回基本文字內容
            word_info['完整內容'] = '\n'.join(lines)
            
            return word_info
            
        except Exception as e:
            print(f"解析 Word 檔案時發生錯誤: {e}")
            return {}
    
    def parse_files(self, excel_path: str, word_path: Optional[str] = None) -> Dict:
        """
        解析所有檔案並整合資訊
        
        Args:
            excel_path: Excel 檔案路徑
            word_path: Word 檔案路徑（選填）
            
        Returns:
            完整的書籍資訊
        """
        # 解析 Excel
        book_info = self.parse_excel_file(excel_path)
        
        # 解析 Word（如果提供）
        if word_path:
            word_info = self.parse_word_file(word_path)
            book_info.update(word_info)
        
        return book_info


if __name__ == "__main__":
    # 測試
    parser = PublisherFileParser()
    
    excel_file = r'上傳檔案/F5027 (1).xls'
    word_file = r'上傳檔案/F5027_新書資訊 (1).doc'
    
    try:
        result = parser.parse_files(excel_file, word_file)
        print("解析結果：")
        for key, value in result.items():
            if key != '完整內容':  # 完整內容太長，不顯示
                print(f"{key}: {value}")
    except Exception as e:
        print(f"錯誤: {e}")
