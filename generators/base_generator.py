"""
動態格式生成器
根據通路配置生成對應格式的檔案
"""
import pandas as pd
from datetime import datetime
from typing import Dict, Any, Optional
from abc import ABC, abstractmethod


class BaseGenerator(ABC):
    """生成器基類"""
    
    def __init__(self, channel_config: Dict):
        self.config = channel_config
        self.template_path = channel_config.get('template_path')
        self.field_mapping = channel_config.get('field_mapping', {})
        self.default_values = channel_config.get('default_values', {})
        self.code_mapping = channel_config.get('code_mapping', {})
        self.required_fields = channel_config.get('required_fields', [])
    
    @abstractmethod
    def generate(self, book_data: Dict, output_path: str) -> bool:
        """生成檔案"""
        pass
    
    def apply_field_mapping(self, book_data: Dict) -> Dict:
        """應用欄位對應"""
        mapped_data = {}
        
        # 對應標準欄位到通路欄位
        for standard_field, channel_field in self.field_mapping.items():
            if standard_field in book_data:
                value = book_data[standard_field]
                
                # 應用代碼轉換
                if standard_field in self.code_mapping:
                    value = self._apply_code_mapping(standard_field, value)
                
                # 應用資料轉換
                value = self._apply_data_transform(standard_field, value)
                
                mapped_data[channel_field] = value
        
        # 特殊處理：商品簡介使用 Word 檔案的內容
        if 'description' in book_data or 'full_content' in book_data:
            for field in self.field_mapping.values():
                if '*商品簡介' in field or '商品簡介' in field:
                    # 優先使用 description，其次使用 full_content
                    content = book_data.get('description', book_data.get('full_content', ''))
                    if content:
                        # 限制 10000 字
                        mapped_data[field] = content[:10000]
                    break
        
        # 特殊處理：售價 = 定價
        if 'price' in book_data:
            for std_field, channel_field in self.field_mapping.items():
                if '售價' in channel_field and '計價基準' in channel_field:
                    mapped_data[channel_field] = book_data['price']
                    break
        
        # 特殊處理：ISBN 同時填入 EAN 和 ISBN 欄位
        if 'isbn' in book_data:
            # 已經在field_mapping中對應到 *商品條碼(EAN)
            # 這裡額外填入純 ISBN 欄位
            mapped_data['ISBN'] = str(book_data['isbn'])
        
        # 添加預設值
        for field, default_value in self.default_values.items():
            if field not in mapped_data:
                mapped_data[field] = default_value
        
        return mapped_data
    
    def _apply_code_mapping(self, field: str, value: Any) -> Any:
        """應用代碼對應"""
        code_map = self.code_mapping.get(field, {})
        
        if not code_map:
            return value
        
        # 查找對應的代碼
        value_str = str(value).strip()
        return code_map.get(value_str, value)
    
    def _apply_data_transform(self, field: str, value: Any) -> Any:
        """應用資料轉換"""
        if value is None or str(value).strip() == '':
            return value
        
        # ISBN 處理 - 對應到 EAN 時移除連字號，對應到 ISBN 時保留
        if field == 'isbn':
            # 如果目標欄位包含 'EAN' 或 '條碼'，移除連字號
            target_field = self.field_mapping.get(field, '')
            if 'EAN' in target_field or '條碼' in target_field:
                # EAN 需要移除連字號
                return str(value).replace('-', '').replace('－', '')
            else:
                # ISBN 保留原格式
                return str(value)
        
        # 數字欄位處理
        if field in ['price', 'pages', 'weight']:
            try:
                value_str = str(value).replace(',', '')
                return int(float(value_str))
            except:
                return value
        
        # 尺寸欄位處理
        if field in ['length', 'width', 'thickness']:
            try:
                return float(value)
            except:
                return value
        
        # 日期格式處理
        if field in ['publish_date']:
            try:
                if '/' in str(value):
                    date_obj = datetime.strptime(str(value), '%Y/%m/%d')
                else:
                    date_obj = datetime.strptime(str(value), '%Y-%m-%d')
                return date_obj.strftime('%Y-%m-%d')
            except:
                return value
        
        return value
    
    def validate_required_fields(self, data: Dict) -> tuple[bool, list]:
        """驗證必填欄位"""
        missing_fields = []
        
        for field in self.required_fields:
            if field not in data or not data[field]:
                missing_fields.append(field)
        
        return len(missing_fields) == 0, missing_fields


class ExcelGenerator(BaseGenerator):
    """Excel 格式生成器"""
    
    def generate(self, book_data: Dict, output_path: str) -> bool:
        """生成 Excel 檔案"""
        try:
            # 應用欄位對應
            mapped_data = self.apply_field_mapping(book_data)
            
            # 特殊處理：價格複製
            if 'price' in book_data and '*定價' in mapped_data:
                price_field = None
                for field in mapped_data.keys():
                    if '售價' in field and 'TWD' in field:
                        price_field = field
                        break
                if price_field and price_field not in mapped_data:
                    mapped_data[price_field] = mapped_data['*定價']
            
            # 特殊處理：出版日期複製到上市日期
            if 'publish_date' in book_data:
                for field in mapped_data.keys():
                    if '上市日期' in field:
                        mapped_data[field] = mapped_data.get('*出版／製造日期\n(yyyy/mm/dd)', '')
            
            # 特殊處理：文學區分
            if 'category' in book_data:
                literature_type = self._determine_literature_type(book_data['category'])
                for field in mapped_data.keys():
                    if '文學區分' in field:
                        mapped_data[field] = literature_type
            
            # 讀取範本
            sheet_name = self.config.get('sheet_name', 'Sheet1')
            header_row = self.config.get('header_row', 0)
            
            # 創建新的 Excel
            with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
                # 讀取所有工作表
                template_sheets = pd.read_excel(self.template_path, sheet_name=None, header=header_row)
                
                for sheet, df in template_sheets.items():
                    if sheet == sheet_name:
                        # 主工作表：清空資料並添加新資料
                        df_output = df.head(0)  # 只保留欄位
                        new_row = pd.Series(mapped_data)
                        df_output = pd.concat([df_output, new_row.to_frame().T], ignore_index=True)
                        df_output.to_excel(writer, sheet_name=sheet, index=False)
                    else:
                        # 其他工作表：保持原樣
                        df.to_excel(writer, sheet_name=sheet, index=False)
            
            print(f"成功生成 Excel 檔案: {output_path}")
            return True
            
        except Exception as e:
            print(f"生成 Excel 檔案時發生錯誤: {e}")
            import traceback
            traceback.print_exc()
            return False
    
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


class GeneratorFactory:
    """生成器工廠"""
    
    @staticmethod
    def create_generator(channel_config: Dict) -> BaseGenerator:
        """根據配置創建對應的生成器"""
        # 目前只支援 Excel 格式
        return ExcelGenerator(channel_config)


if __name__ == "__main__":
    # 測試
    from config_manager import ConfigManager
    from parsers.base_parser import ParserFactory
    
    config_manager = ConfigManager()
    
    # 解析出版社檔案
    publisher_config = config_manager.get_publisher('flagship')
    parser = ParserFactory.create_parser(publisher_config)
    book_data = parser.parse(r'上傳檔案/F5027 (1).xls')
    
    print("解析的資料：")
    for key, value in book_data.items():
        if key != '_raw_data':
            print(f"{key}: {value}")
    
    # 生成通路格式
    channel_config = config_manager.get_channel('kingstone')
    generator = GeneratorFactory.create_generator(channel_config)
    
    success = generator.generate(book_data, '測試輸出_動態.xlsx')
    print(f"\n生成結果: {'成功' if success else '失敗'}")
