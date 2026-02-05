"""
資料轉換模組
將出版社格式轉換為金石堂格式
"""
import pandas as pd
from datetime import datetime
from typing import Dict, Any


class KingstoneConverter:
    """金石堂格式轉換器"""
    
    # 裝訂對應表
    BINDING_MAP = {
        "平裝": "B:平裝",
        "精裝": "H:精裝",
        "活頁裝": "L:活頁裝",
    }
    
    # 尺寸對應表
    SIZE_MAP = {
        "18K": "1:18開",
        "25K": "2:25開",
        "16K": "3:16開",
        "菊8K": "4:菊8K",
    }
    
    # 色彩對應表
    COLOR_MAP = {
        "全彩": "C:全彩印刷",
        "黑白": "M:黑白印刷",
        "套色": "B:套色印刷",
    }
    
    # 附件對應表
    ATTACHMENT_MAP = {
        "無": "N:無",
        "贈品": "F:贈品",
        "配件": "A:配件",
    }
    
    def __init__(self, template_path: str):
        """
        初始化轉換器
        
        Args:
            template_path: 金石堂範本檔案路徑
        """
        self.template_path = template_path
        self.template_df = None
        self.load_template()
    
    def load_template(self):
        """載入金石堂範本"""
        try:
            # 讀取範本，從第4行開始（index 3）作為資料行
            self.template_df = pd.read_excel(
                self.template_path,
                sheet_name='NewProductForBook',
                header=3  # 第4行是欄位名稱
            )
            print(f"成功載入範本，欄位數：{len(self.template_df.columns)}")
        except Exception as e:
            print(f"載入範本時發生錯誤: {e}")
            raise
    
    def convert(self, book_data: Dict[str, Any]) -> Dict[str, Any]:
        """
        將書籍資料轉換為金石堂格式
        
        Args:
            book_data: 出版社提供的書籍資料
            
        Returns:
            金石堂格式的資料字典
        """
        kingstone_data = {}
        
        # 基本資訊
        kingstone_data['*書名／品名'] = book_data.get('書名', '')
        
        # ISBN 處理（移除連字號作為 EAN）
        isbn = book_data.get('ISBN', '')
        kingstone_data['*商品條碼(EAN)'] = isbn.replace('-', '').replace('－', '')
        kingstone_data['ISBN'] = isbn
        
        # 定價
        try:
            price = str(book_data.get('定價', '')).replace(',', '')
            kingstone_data['*定價'] = int(price) if price.isdigit() else ''
            kingstone_data['*售價(計價基準)/TWD'] = kingstone_data['*定價']
        except:
            kingstone_data['*定價'] = ''
            kingstone_data['*售價(計價基準)/TWD'] = ''
        
        # 頁數
        try:
            pages = str(book_data.get('頁數', ''))
            kingstone_data['*頁數'] = int(pages) if pages.isdigit() else ''
        except:
            kingstone_data['*頁數'] = ''
        
        # 裝訂
        binding = book_data.get('裝訂', '')
        kingstone_data['*裝訂'] = self.BINDING_MAP.get(binding, binding)
        
        # 尺寸
        size = book_data.get('尺寸', '')
        kingstone_data['開數'] = self.SIZE_MAP.get(size, '')
        
        # 商品尺寸（cm）
        try:
            kingstone_data['商品尺寸-L\n(CM)'] = float(book_data.get('書長', 0)) if book_data.get('書長') else ''
            kingstone_data['商品尺寸-W\n(CM)'] = float(book_data.get('書寬', 0)) if book_data.get('書寬') else ''
            kingstone_data['商品尺寸-H\n(CM)'] = float(book_data.get('書厚', 0)) if book_data.get('書厚') else ''
        except:
            pass
        
        # 色彩
        color = book_data.get('色彩', '')
        kingstone_data['內頁色彩'] = self.COLOR_MAP.get(color, '')
        
        # 產品重量
        try:
            weight = str(book_data.get('書重', ''))
            kingstone_data['產品重量\n(G)'] = int(weight) if weight.isdigit() else ''
        except:
            pass
        
        # 附件
        attachment = book_data.get('附件', '無')
        kingstone_data['附件'] = self.ATTACHMENT_MAP.get(attachment, 'N:無')
        
        # 作者
        kingstone_data['*作者一'] = book_data.get('作者', '')
        
        # CIP 碼
        kingstone_data['*圖書分類號(CIP)\n(建議填寫)\n(未填則不檢核)'] = book_data.get('CIP碼', '')
        
        # 原文書名
        kingstone_data['原文書名'] = book_data.get('原文書名', '')
        
        # 類別
        kingstone_data['廠商建議分類\n(限13個中文字)'] = book_data.get('類別', '')
        
        # 供應商
        kingstone_data['供應商名稱'] = book_data.get('供應廠商', '')
        
        # 日期處理
        pub_date = book_data.get('出版日期', '')
        if pub_date:
            try:
                # 轉換日期格式
                if '/' in pub_date:
                    date_obj = datetime.strptime(pub_date, '%Y/%m/%d')
                else:
                    date_obj = datetime.strptime(pub_date, '%Y-%m-%d')
                formatted_date = date_obj.strftime('%Y-%m-%d')
                kingstone_data['*出版／製造日期\n(yyyy/mm/dd)'] = formatted_date
                kingstone_data['*上市日期\n(yyyy/mm/dd)'] = formatted_date
            except:
                kingstone_data['*出版／製造日期\n(yyyy/mm/dd)'] = pub_date
                kingstone_data['*上市日期\n(yyyy/mm/dd)'] = pub_date
        
        # 預設值
        kingstone_data['*商品語言'] = '1:中文繁體'
        kingstone_data['出版地'] = '0:台灣'
        kingstone_data['*限制級否'] = 'N:普通級'
        kingstone_data['*幣別'] = 'TWD新台幣'
        kingstone_data['*最小單位內含數量\n(ex:3本/1套，請填"3")'] = 1
        kingstone_data['*退貨類型'] = '1:一般可退'
        kingstone_data['*文學區分'] = self._determine_literature_type(book_data.get('類別', ''))
        kingstone_data['版別'] = '1:初版'
        
        # 商品簡介（從 Word 檔案內容）
        if '完整內容' in book_data:
            content = book_data['完整內容'][:10000]  # 限制 10000 字
            kingstone_data['*商品簡介\n(限10,000個中文字)'] = content
        
        return kingstone_data
    
    def _determine_literature_type(self, category: str) -> str:
        """根據類別判斷文學區分"""
        if not category:
            return '2:非文學'
        
        literature_keywords = ['文學', '小說', '散文', '詩', '戲劇']
        
        for keyword in literature_keywords:
            if keyword in category:
                if '翻譯' in category or '外國' in category:
                    return '2:翻譯文學'
                else:
                    return '1:華文文學'
        
        return '2:非文學'
    
    def create_excel(self, kingstone_data: Dict[str, Any], output_path: str):
        """
        創建金石堂格式的 Excel 檔案
        
        Args:
            kingstone_data: 金石堂格式的資料
            output_path: 輸出檔案路徑
        """
        try:
            # 讀取原始範本（包含所有格式）
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # 讀取範本
                template_wb = pd.read_excel(
                    self.template_path,
                    sheet_name=None,
                    header=3
                )
                
                # 創建一個新的資料行
                new_row = pd.Series(kingstone_data)
                
                # 將資料寫入
                for sheet_name, df in template_wb.items():
                    if sheet_name == 'NewProductForBook':
                        # 清空範例資料（保留第一行範例）
                        df_output = df.head(0)  # 只保留欄位名稱
                        # 添加新資料
                        df_output = pd.concat([df_output, new_row.to_frame().T], ignore_index=True)
                        df_output.to_excel(writer, sheet_name=sheet_name, index=False)
                    else:
                        df.to_excel(writer, sheet_name=sheet_name, index=False)
            
            print(f"成功創建 Excel 檔案: {output_path}")
            return True
            
        except Exception as e:
            print(f"創建 Excel 檔案時發生錯誤: {e}")
            import traceback
            traceback.print_exc()
            return False


if __name__ == "__main__":
    # 測試
    from parser import PublisherFileParser
    
    # 解析出版社檔案
    parser = PublisherFileParser()
    book_data = parser.parse_files(
        r'上傳檔案/F5027 (1).xls',
        r'上傳檔案/F5027_新書資訊 (1).doc'
    )
    
    print("解析的資料：")
    for key, value in book_data.items():
        if key != '完整內容':
            print(f"{key}: {value}")
    
    # 轉換為金石堂格式
    converter = KingstoneConverter(r'通路格式/金石堂新品批次提報格式.xlsx')
    kingstone_data = converter.convert(book_data)
    
    print("\n轉換後的資料：")
    for key, value in kingstone_data.items():
        if key != '*商品簡介\n(限10,000個中文字)':
            print(f"{key}: {value}")
    
    # 創建 Excel
    converter.create_excel(kingstone_data, '測試輸出.xlsx')
