import pandas as pd
from bs4 import BeautifulSoup
import chardet

print("=" * 80)
print("1. 分析出版社提供的 Excel 檔案 (F5027 (1).xls - HTML格式)")
print("=" * 80)

try:
    # 偵測編碼
    with open(r'上傳檔案/F5027 (1).xls', 'rb') as f:
        raw_data = f.read()
        detected = chardet.detect(raw_data)
        print(f"偵測到的編碼: {detected}")
    
    # 使用偵測到的編碼讀取
    dfs = pd.read_html(r'上傳檔案/F5027 (1).xls', encoding=detected['encoding'])
    
    print(f"\n找到 {len(dfs)} 個表格")
    
    for i, df in enumerate(dfs):
        print(f"\n表格 {i+1}:")
        print(f"  - 行數: {len(df)}, 列數: {len(df.columns)}")
        print(f"  - 欄位名稱: {list(df.columns)}")
        print(f"\n完整資料:")
        print(df.to_string())
        print("\n" + "-" * 80)
        
except Exception as e:
    print(f"讀取出版社 Excel 時發生錯誤: {e}")
    import traceback
    traceback.print_exc()

print("\n" + "=" * 80)
print("2. 分析出版社提供的 Word 檔案 (F5027_新書資訊 (1).doc - HTML格式)")
print("=" * 80)

try:
    # 偵測編碼
    with open(r'上傳檔案/F5027_新書資訊 (1).doc', 'rb') as f:
        raw_data = f.read()
        detected = chardet.detect(raw_data)
        print(f"偵測到的編碼: {detected}")
    
    # 讀取 HTML 格式
    with open(r'上傳檔案/F5027_新書資訊 (1).doc', 'r', encoding=detected['encoding']) as f:
        html_content = f.read()
    
    soup = BeautifulSoup(html_content, 'html.parser')
    
    # 提取文字內容
    text = soup.get_text()
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    
    print(f"\n文字行數: {len(lines)}")
    print(f"\n前50行內容:")
    for i, line in enumerate(lines[:50]):
        print(f"  {i+1}. {line}")
    
    # 查找表格
    tables = soup.find_all('table')
    print(f"\n\n找到 {len(tables)} 個表格")
    
    if tables:
        for idx, table in enumerate(tables):
            print(f"\n表格 {idx+1}:")
            try:
                table_dfs = pd.read_html(str(table))
                if table_dfs:
                    print(table_dfs[0].to_string())
            except:
                pass
    
except Exception as e:
    print(f"讀取出版社 Word 時發生錯誤: {e}")
    import traceback
    traceback.print_exc()

print("\n" + "=" * 80)
print("3. 分析金石堂的格式檔案（重新讀取，找出正確的欄位名稱行）")
print("=" * 80)

try:
    # 先讀取前幾行看看結構
    kingstone_raw = pd.read_excel(
        r'通路格式/金石堂新品批次提報格式.xlsx',
        sheet_name='NewProductForBook',
        header=None,
        nrows=5
    )
    
    print("\n前5行原始資料:")
    print(kingstone_raw.to_string())
    
    # 從第2行開始作為欄位名稱（索引1）
    kingstone_df = pd.read_excel(
        r'通路格式/金石堂新品批次提報格式.xlsx',
        sheet_name='NewProductForBook',
        header=2  # 第3行作為欄位名稱
    )
    
    print(f"\n\n實際欄位數: {len(kingstone_df.columns)}")
    print(f"資料行數: {len(kingstone_df)}")
    
    # 顯示有實際名稱的欄位
    print(f"\n主要欄位名稱（前40個）:")
    for i, col in enumerate(list(kingstone_df.columns)[:40]):
        print(f"    {i+1}. {col}")
    
except Exception as e:
    print(f"讀取金石堂格式時發生錯誤: {e}")
    import traceback
    traceback.print_exc()
