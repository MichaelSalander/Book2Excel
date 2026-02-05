"""
千魚出版社專屬解析器
- Word: .docx格式，8欄複雜表格結構
"""
from typing import Dict


class QianyuWordParser:
    """千魚 Word 解析器"""
    
    def __init__(self, publisher_config: Dict):
        self.config = publisher_config
        self.encoding = publisher_config.get('encoding', 'UTF-8')
        self.fields = publisher_config.get('fields', {})
    
    def parse(self, file_path: str) -> Dict:
        """解析千魚的.docx檔案（8欄複雜表格）"""
        try:
            from docx import Document
            doc = Document(file_path)
            
            # 提取所有段落文字（作為description）
            paragraphs = [para.text.strip() for para in doc.paragraphs if para.text.strip()]
            full_text = '\n'.join(paragraphs)
            
            # 提取表格資料
            book_data = {}
            
            for table in doc.tables:
                # 遍歷每一個儲存格，尋找欄位名稱
                for row in table.rows:
                    cells = [cell.text.strip() for cell in row.cells]
                    
                    # 在整行中尋找所有配置的欄位
                    for cell_idx, cell_text in enumerate(cells):
                        # 清理cell_text中的換行符號
                        cell_text = cell_text.replace('\n', '').strip()
                        
                        for pub_field, std_field in self.fields.items():
                            # 精確匹配
                            if pub_field == cell_text:
                                # 欄位值在下一個儲存格
                                if cell_idx + 1 < len(cells):
                                    field_value = cells[cell_idx + 1].replace('\n', ' ').strip()
                                    if field_value and field_value != pub_field:
                                        # 避免重複覆蓋（保留第一個找到的值）
                                        if std_field not in book_data:
                                            book_data[std_field] = field_value
            
            # 特殊處理：內容簡介和作者簡介通常是大段文字
            # 如果description欄位是從表格抓到的短文字，用段落文字覆蓋
            if 'description' in book_data and len(book_data['description']) < 100 and full_text:
                book_data['description'] = full_text
            elif 'description' not in book_data and full_text:
                book_data['description'] = full_text
            
            # 加入full_content
            book_data['full_content'] = full_text
            
            return book_data
            
        except Exception as e:
            print(f"千魚Word解析錯誤: {e}")
            import traceback
            traceback.print_exc()
            return {}
