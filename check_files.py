import os

print("檢查檔案類型：\n")

files = [
    r'上傳檔案/F5027 (1).xls',
    r'上傳檔案/F5027_新書資訊 (1).doc',
    r'通路格式/金石堂新品批次提報格式.xlsx'
]

for file in files:
    if os.path.exists(file):
        size = os.path.getsize(file)
        print(f"檔案: {file}")
        print(f"  大小: {size} bytes")
        
        # 讀取前100個字節查看檔案類型
        with open(file, 'rb') as f:
            header = f.read(100)
            print(f"  檔案開頭（前50 bytes）: {header[:50]}")
            print(f"  檔案開頭（text）: {header[:50]}")
        print()
    else:
        print(f"檔案不存在: {file}\n")
