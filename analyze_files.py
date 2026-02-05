import pandas as pd
from docx import Document
import sys

print("=" * 80)
print("1. 分析出版社提供的 Excel 檔案 (F5027 (1).xls)")
print("=" * 80)

try:
    # 讀取出版社的 Excel 檔案 (使用 xlrd 引擎處理舊版 .xls 檔案)
    publisher_excel = pd.read_excel(r'上傳檔案/F5027 (1).xls', sheet_name=None, engine='xlrd')
    
    print(f"\n工作表數量: {len(publisher_excel)}")
    for sheet_name, df in publisher_excel.items():
        print(f"\n工作表名稱: '{sheet_name}'")
        print(f"  - 行數: {len(df)}, 列數: {len(df.columns)}")
        print(f"  - 欄位名稱: {list(df.columns)}")
        print(f"\n前5筆資料預覽:")
        print(df.head(5).to_string())
        print("\n")
except Exception as e:
    print(f"讀取出版社 Excel 時發生錯誤: {e}")

print("\n" + "=" * 80)
print("2. 分析出版社提供的 Word 檔案 (F5027_新書資訊 (1).doc)")
print("=" * 80)

try:
    # 讀取出版社的 Word 檔案
    doc = Document(r'上傳檔案/F5027_新書資訊 (1).doc')
    
    print(f"\n段落數量: {len(doc.paragraphs)}")
    print(f"表格數量: {len(doc.tables)}")
    
    print("\n前10個段落:")
    for i, para in enumerate(doc.paragraphs[:10]):
        if para.text.strip():
            print(f"  段落 {i+1}: {para.text[:100]}")
    
    if doc.tables:
        print("\n表格內容:")
        for i, table in enumerate(doc.tables):
            print(f"\n  表格 {i+1}: {len(table.rows)} 行 x {len(table.columns)} 列")
            # 顯示表格前3行
            for j, row in enumerate(table.rows[:3]):
                row_data = [cell.text.strip() for cell in row.cells]
                print(f"    行 {j+1}: {row_data}")
except Exception as e:
    print(f"讀取出版社 Word 時發生錯誤: {e}")

print("\n" + "=" * 80)
print("3. 分析金石堂的格式檔案 (金石堂新品批次提報格式.xlsx)")
print("=" * 80)

try:
    # 金石堂的格式，讀取時跳過標題行
    kingstone_excel = pd.read_excel(r'通路格式/金石堂新品批次提報格式.xlsx', sheet_name='NewProductForBook', header=2)
    
    print(f"\n工作表名稱: 'NewProductForBook'")
    print(f"  - 行數: {len(kingstone_excel)}, 列數: {len(kingstone_excel.columns)}")
    print(f"\n實際欄位名稱（前20個）:")
    for i, col in enumerate(list(kingstone_excel.columns)[:20]):
        print(f"    {i+1}. {col}")
    
    print(f"\n範例資料（第2行）:")
    if len(kingstone_excel) > 0:
        first_row = kingstone_excel.iloc[0]
        for col in list(kingstone_excel.columns)[:20]:
            value = first_row[col]
            if pd.notna(value):
                print(f"    {col}: {value}")
                
except Exception as e:
    print(f"讀取金石堂格式時發生錯誤: {e}")
