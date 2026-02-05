import pandas as pd
from bs4 import BeautifulSoup

print("=" * 80)
print("1. 分析出版社提供的 Excel 檔案 (F5027 (1).xls - HTML格式)")
print("=" * 80)

try:
    # 讀取 HTML 格式的表格
    dfs = pd.read_html(r'上傳檔案/F5027 (1).xls', encoding='utf-8')
    
    print(f"\n找到 {len(dfs)} 個表格")
    
    for i, df in enumerate(dfs):
        print(f"\n表格 {i+1}:")
        print(f"  - 行數: {len(df)}, 列數: {len(df.columns)}")
        print(f"  - 欄位名稱: {list(df.columns)}")
        print(f"\n前5筆資料:")
        print(df.head(5).to_string())
        print("\n" + "-" * 80)
        
except Exception as e:
    print(f"讀取出版社 Excel 時發生錯誤: {e}")
    import traceback
    traceback.print_exc()

print("\n" + "=" * 80)
print("2. 分析出版社提供的 Word 檔案 (F5027_新書資訊 (1).doc - HTML格式)")
print("=" * 80)

try:
    # 讀取 HTML 格式
    with open(r'上傳檔案/F5027_新書資訊 (1).doc', 'r', encoding='utf-8') as f:
        html_content = f.read()
    
    soup = BeautifulSoup(html_content, 'html.parser')
    
    # 提取文字內容
    text = soup.get_text()
    lines = [line.strip() for line in text.split('\n') if line.strip()]
    
    print(f"\n文字行數: {len(lines)}")
    print(f"\n前20行內容:")
    for i, line in enumerate(lines[:20]):
        print(f"  {i+1}. {line[:100]}")
    
    # 查找表格
    tables = soup.find_all('table')
    print(f"\n\n找到 {len(tables)} 個表格")
    
    if tables:
        table_dfs = pd.read_html(str(tables[0]))
        if table_dfs:
            print(f"\n第一個表格的資料:")
            print(table_dfs[0].to_string())
    
except Exception as e:
    print(f"讀取出版社 Word 時發生錯誤: {e}")
    import traceback
    traceback.print_exc()

print("\n" + "=" * 80)
print("3. 分析金石堂的格式檔案 (金石堂新品批次提報格式.xlsx)")
print("=" * 80)

try:
    # 讀取金石堂的真實 Excel 格式，從第3行開始（header=2表示第3行作為欄位名稱）
    kingstone_df = pd.read_excel(
        r'通路格式/金石堂新品批次提報格式.xlsx',
        sheet_name='NewProductForBook',
        header=1  # 第2行作為欄位名稱
    )
    
    print(f"\n  - 行數: {len(kingstone_df)}, 列數: {len(kingstone_df.columns)}")
    print(f"\n欄位名稱:")
    for i, col in enumerate(kingstone_df.columns):
        print(f"    {i+1}. {col}")
    
    print(f"\n第1筆範例資料（有值的欄位）:")
    if len(kingstone_df) > 0:
        first_row = kingstone_df.iloc[0]
        for col in kingstone_df.columns:
            value = first_row[col]
            if pd.notna(value) and str(value).strip():
                print(f"    {col}: {value}")
    
except Exception as e:
    print(f"讀取金石堂格式時發生錯誤: {e}")
    import traceback
    traceback.print_exc()
