"""
配置管理模組
負責讀取和管理出版社、通路的配置
"""
import json
import os
from typing import Dict, List, Optional


class ConfigManager:
    """配置管理器"""
    
    def __init__(self, config_path: str = 'configs/config.json'):
        self.config_path = config_path
        self.config = self._load_config()
    
    def _load_config(self) -> Dict:
        """載入配置檔案"""
        try:
            with open(self.config_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            print(f"載入配置檔案時發生錯誤: {e}")
            return {"publishers": {}, "channels": {}, "field_mappings": {}}
    
    def get_publishers(self) -> Dict:
        """獲取所有出版社配置"""
        return self.config.get('publishers', {})
    
    def get_publisher(self, publisher_code: str) -> Optional[Dict]:
        """獲取特定出版社配置"""
        return self.config.get('publishers', {}).get(publisher_code)
    
    def get_publisher_list(self) -> List[Dict]:
        """獲取出版社列表（供前端使用）"""
        publishers = []
        for code, info in self.config.get('publishers', {}).items():
            publishers.append({
                'code': code,
                'name': info.get('name'),
                'description': info.get('description', ''),
                'requires_word': info.get('requires_word', False)
            })
        return publishers
    
    def get_channels(self) -> Dict:
        """獲取所有通路配置"""
        return self.config.get('channels', {})
    
    def get_channel(self, channel_code: str) -> Optional[Dict]:
        """獲取特定通路配置"""
        return self.config.get('channels', {}).get(channel_code)
    
    def get_channel_list(self) -> List[Dict]:
        """獲取通路列表（供前端使用）"""
        channels = []
        for code, info in self.config.get('channels', {}).items():
            # 檢查範本檔案是否存在
            template_exists = os.path.exists(info.get('template_path', ''))
            channels.append({
                'code': code,
                'name': info.get('name'),
                'description': info.get('description', ''),
                'available': template_exists
            })
        return channels
    
    def get_field_mapping(self, publisher_code: str, channel_code: str) -> Optional[Dict]:
        """獲取出版社到通路的欄位對應配置"""
        mapping_key = f"{publisher_code}_to_{channel_code}"
        return self.config.get('field_mappings', {}).get(mapping_key)
    
    def get_publisher_fields(self, publisher_code: str) -> Dict:
        """獲取出版社的欄位定義"""
        publisher = self.get_publisher(publisher_code)
        if publisher:
            return publisher.get('fields', {})
        return {}
    
    def get_channel_field_mapping(self, channel_code: str) -> Dict:
        """獲取通路的欄位對應"""
        channel = self.get_channel(channel_code)
        if channel:
            return channel.get('field_mapping', {})
        return {}
    
    def get_channel_code_mapping(self, channel_code: str, field_name: str) -> Dict:
        """獲取通路特定欄位的代碼對應表"""
        channel = self.get_channel(channel_code)
        if channel:
            code_mappings = channel.get('code_mapping', {})
            return code_mappings.get(field_name, {})
        return {}
    
    def get_channel_default_values(self, channel_code: str) -> Dict:
        """獲取通路的預設值"""
        channel = self.get_channel(channel_code)
        if channel:
            return channel.get('default_values', {})
        return {}
    
    def get_channel_required_fields(self, channel_code: str) -> List[str]:
        """獲取通路的必填欄位"""
        channel = self.get_channel(channel_code)
        if channel:
            return channel.get('required_fields', [])
        return []


if __name__ == "__main__":
    # 測試
    manager = ConfigManager()
    
    print("=" * 80)
    print("可用的出版社：")
    print("=" * 80)
    for pub in manager.get_publisher_list():
        print(f"代碼: {pub['code']}")
        print(f"名稱: {pub['name']}")
        print(f"說明: {pub['description']}")
        print()
    
    print("=" * 80)
    print("可用的通路：")
    print("=" * 80)
    for ch in manager.get_channel_list():
        status = "✓ 可用" if ch['available'] else "✗ 範本缺失"
        print(f"代碼: {ch['code']}")
        print(f"名稱: {ch['name']}")
        print(f"狀態: {status}")
        print(f"說明: {ch['description']}")
        print()
