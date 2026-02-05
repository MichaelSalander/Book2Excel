# 報品格式轉換系統 - 使用說明

## 🎉 系統功能

### ✨ 新功能
- ✅ **支援多出版社** - 可選擇不同出版社的檔案格式
- ✅ **支援多通路** - 可轉換為不同通路的上架格式
- ✅ **動態解析** - 根據出版社配置自動適配解析邏輯
- ✅ **動態轉換** - 根據通路配置自動生成對應格式
- ✅ **可擴展架構** - 輕鬆添加新的出版社和通路

---

## 🚀 快速開始

### 1. 啟動系統
```bash
python app.py
```

### 2. 開啟瀏覽器
訪問：**http://localhost:5000**

### 3. 使用流程
1. **選擇出版社** - 從下拉選單選擇檔案來源的出版社
2. **選擇通路** - 從下拉選單選擇要轉換的目標通路
3. **上傳檔案** - 上傳出版社提供的 Excel 和 Word 檔案
4. **預覽資料** - 檢查解析後的書籍資訊
5. **轉換格式** - 一鍵轉換為選定通路的格式
6. **下載結果** - 下載生成的 Excel 檔案

---

## 📚 目前支援的出版社

### 1. 旗標 (flagship)
- **檔案格式**：HTML 格式的 .xls 和 .doc
- **編碼**：Big5
- **特點**：需上傳 Excel 和 Word 兩個檔案

### 2. 悅知 (yoyo)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

### 3. 四季 (seasons)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

### 4. 春天 (spring)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

### 5. 千魚 (qianyu)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

### 6. 聚光 (spotlight)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

### 7. 皇冠 (crown)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

### 8. 光田 (kohten)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

### 9. 尖端 (sharp_point)
- **檔案格式**：Word 格式
- **編碼**：UTF-8
- **特點**：僅需上傳 Word 檔案

---

## 🏪 目前支援的通路

### 1. 金石堂 (kingstone) ✅
- **狀態**：可用
- **範本**：通路格式/金石堂新品批次提報格式.xlsx
- **欄位數**：77 個欄位
- **必填欄位**：23 個

### 2. momo1 ⚠️
- **狀態**：範本缺失
- **說明**：需要提供 momo1 的報品格式範本檔案

### 3. momo2 ⚠️
- **狀態**：範本缺失
- **說明**：需要提供 momo2 的報品格式範本檔案

### 4. 紀伊國屋 (kinokuniya) ⚠️
- **狀態**：範本缺失
- **說明**：需要提供紀伊國屋的報品格式範本檔案

### 5. 光南 (kuang_nan) ⚠️
- **狀態**：範本缺失
- **說明**：需要提供光南的報品格式範本檔案

---

## 📁 系統架構

```
報品工具/
├── app.py                          # Flask 主程式
├── config_manager.py               # 配置管理器
├── configs/
│   └── config.json                # 出版社和通路配置
├── parsers/
│   └── base_parser.py             # 動態解析器
├── generators/
│   └── base_generator.py          # 動態生成器
├── templates/
│   └── index.html                 # 前端頁面
├── static/
│   ├── css/style.css              # 樣式
│   └── js/main.js                 # JavaScript
├── uploads/                       # 上傳暫存
├── outputs/                       # 輸出檔案
└── 通路格式/                      # 通路範本
    └── 金石堂新品批次提報格式.xlsx
```

---

## ⚙️ 如何添加新的出版社

### 步驟 1：編輯配置檔案
編輯 `configs/config.json`，在 `publishers` 區塊添加：

```json
"your_publisher_code": {
  "name": "出版社名稱",
  "code": "your_publisher_code",
  "file_format": "excel",  // 或 "html_xls"
  "encoding": "UTF-8",     // 或 "Big5"
  "fields": {
    "出版社欄位名稱": "標準欄位名稱",
    "書名": "book_title",
    "作者": "author",
    "ISBN": "isbn"
    // ... 更多欄位
  },
  "description": "出版社說明"
}
```

### 步驟 2：重啟系統
重新啟動應用程式，新出版社會自動出現在下拉選單中。

---

## 🏪 如何添加新的通路

### 步驟 1：準備範本檔案
將通路的報品格式範本 Excel 檔案放入 `通路格式/` 資料夾。

### 步驟 2：編輯配置檔案
編輯 `configs/config.json`，在 `channels` 區塊添加：

```json
"your_channel_code": {
  "name": "通路名稱",
  "code": "your_channel_code",
  "template_path": "通路格式/你的範本.xlsx",
  "sheet_name": "工作表名稱",
  "header_row": 1,
  "required_fields": [
    "必填欄位1",
    "必填欄位2"
  ],
  "field_mapping": {
    "book_title": "通路的書名欄位",
    "author": "通路的作者欄位",
    "isbn": "通路的ISBN欄位"
    // ... 更多對應
  },
  "default_values": {
    "語言": "繁體中文",
    "幣別": "TWD"
    // ... 預設值
  },
  "code_mapping": {
    "binding": {
      "平裝": "01",
      "精裝": "02"
    }
    // ... 代碼對應
  },
  "description": "通路說明"
}
```

### 步驟 3：重啟系統
重新啟動應用程式，新通路會自動出現在下拉選單中。

---

## 🔧 配置檔案說明

### 出版社配置 (publishers)
- `name`: 出版社名稱（顯示用）
- `code`: 出版社代碼（唯一識別）
- `file_format`: 檔案格式 (`excel`, `html_xls`)
- `encoding`: 檔案編碼 (`UTF-8`, `Big5`)
- `fields`: 出版社欄位到標準欄位的對應
- `description`: 說明文字

### 通路配置 (channels)
- `name`: 通路名稱
- `code`: 通路代碼
- `template_path`: 範本檔案路徑
- `sheet_name`: 工作表名稱
- `header_row`: 欄位名稱所在行（0-based）
- `required_fields`: 必填欄位列表
- `field_mapping`: 標準欄位到通路欄位的對應
- `default_values`: 預設值
- `code_mapping`: 代碼轉換表
- `description`: 說明文字

### 標準欄位名稱
系統使用以下標準欄位名稱進行中間轉換：
- `book_title`: 書名
- `author`: 作者
- `isbn`: ISBN
- `price`: 定價
- `publish_date`: 出版日期
- `pages`: 頁數
- `binding`: 裝訂
- `size`: 尺寸/開數
- `color`: 色彩
- `attachment`: 附件
- `cip`: CIP碼
- `category`: 類別
- `supplier`: 供應商
- `length`, `width`, `thickness`: 長寬高
- `weight`: 重量

---

## 🎯 使用範例

### 範例 1：旗標科技 → 金石堂
1. 選擇出版社：旗標科技
2. 選擇通路：金石堂
3. 上傳：F5027 (1).xls 和 F5027_新書資訊 (1).doc
4. 系統自動：
   - 用 Big5 編碼解析 HTML 格式
   - 提取書籍資訊
   - 轉換為金石堂的 77 個欄位
   - 應用代碼對應（平裝→B:平裝）
   - 填入預設值
5. 下載金石堂格式的 Excel

### 範例 2：添加其他出版社
假設要添加「天下文化」：
```json
"commonwealth": {
  "name": "天下文化",
  "code": "commonwealth",
  "file_format": "excel",
  "encoding": "UTF-8",
  "fields": {
    "書籍名稱": "book_title",
    "主要作者": "author",
    "國際書號": "isbn",
    "建議售價": "price"
  },
  "description": "天下文化標準 Excel 格式"
}
```

---

## 📊 API 端點

### 獲取出版社列表
```
GET /api/publishers
```

### 獲取通路列表
```
GET /api/channels
```

### 上傳檔案
```
POST /api/upload
Form Data:
  - publisher: 出版社代碼
  - channel: 通路代碼
  - excel_file: Excel 檔案
  - word_file: Word 檔案（選填）
```

### 解析檔案
```
GET /api/parse/<task_id>?publisher=<code>
```

### 轉換格式
```
POST /api/convert/<task_id>
JSON:
  - data: 書籍資料
  - channel: 通路代碼
```

### 下載檔案
```
GET /api/download/<filename>
```

---

## ⚠️ 注意事項

1. **範本檔案**：通路範本必須存在才能使用該通路
2. **欄位對應**：需要正確配置出版社欄位到標準欄位的對應
3. **代碼轉換**：不同通路的代碼格式可能不同，需配置對應表
4. **編碼處理**：確保配置正確的檔案編碼
5. **必填欄位**：系統會自動填入預設值，但仍需檢查是否完整

---

## 🐛 常見問題

### Q: 為什麼通路顯示「範本缺失」？
**A**: 需要將該通路的範本檔案放入 `通路格式/` 資料夾，並在配置中正確指定路徑。

### Q: 如何修改欄位對應？
**A**: 編輯 `configs/config.json`，修改對應的 `field_mapping` 區塊。

### Q: 新增出版社後沒有出現？
**A**: 確認配置格式正確，重啟應用程式。

### Q: 轉換後欄位不正確？
**A**: 檢查配置中的 `field_mapping` 和 `code_mapping` 是否正確。

---

## 🔄 系統優勢

### 可擴展性
- 添加新出版社：只需編輯配置檔案
- 添加新通路：提供範本 + 編輯配置
- 無需修改程式碼

### 靈活性
- 支援不同檔案格式（HTML、Excel 等）
- 支援不同編碼（Big5、UTF-8 等）
- 自動代碼轉換

### 維護性
- 配置與程式碼分離
- 清晰的模組結構
- 易於除錯和測試

---

## 📞 技術支援

遇到問題請檢查：
1. 終端機輸出訊息
2. 瀏覽器開發者工具 Console
3. `configs/config.json` 配置是否正確
4. 範本檔案是否存在

---

## 🎉 開始使用

系統已準備就緒！訪問 **http://localhost:5000** 開始轉換報品格式。
