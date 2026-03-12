import pandas as pd
import win32com.client
import os

base_dir = r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案"
ppt_path = os.path.join(base_dir, "1150223-滙入照片.pptm")
excel_1 = os.path.join(base_dir, "照片說明表.xlsx")
excel_2 = os.path.join(base_dir, "nikon照片說明表_v6.xlsx")

def clean_val(val):
    if pd.isna(val) or val is None:
        return ""
    return str(val).strip()

mapping = {}

# 1. 讀取 Excel 1 (iPhone 照片, 較舊的 9 欄)
print("讀取 照片說明表.xlsx ...")
df1 = pd.read_excel(excel_1)
for _, row in df1.iterrows():
    filename = clean_val(row.get('檔名'))
    if not filename:
        continue
    
    desc = clean_val(row.get('正式照片說明'))
    loc = clean_val(row.get('空間定位'))
    obj = clean_val(row.get('物件標的'))
    cond = clean_val(row.get('狀態情形'))
    finding = clean_val(row.get('判斷結論'))
    phase = clean_val(row.get('時間軸階段'))
    
    text = f"【照片說明】\n{desc}\n\n"
    text += f"【鑑識細節】\n"
    text += f"空間定位：{loc}\n"
    text += f"物件標的：{obj}\n"
    text += f"狀態情形：{cond}\n"
    text += f"判斷結論：{finding}\n"
    text += f"時間軸階段：{phase}\n"
    
    mapping[filename] = text

# 2. 讀取 Excel 2 (Nikon 照片, v6 格式 16 欄)
print("讀取 nikon照片說明表_v6.xlsx ...")
df2 = pd.read_excel(excel_2)
for _, row in df2.iterrows():
    filename = clean_val(row.get('檔名'))
    if not filename:
        continue
    
    desc = clean_val(row.get('正式照片說明'))
    level = clean_val(row.get('推論層級'))
    loc = clean_val(row.get('空間定位'))
    obj = clean_val(row.get('物件標的'))
    cond = clean_val(row.get('狀態情形'))
    method = clean_val(row.get('鑑識方法'))
    quant = clean_val(row.get('量化數據'))
    finding = clean_val(row.get('判斷結論'))
    phase = clean_val(row.get('時間軸Phase'))
    hotzone = clean_val(row.get('熱區等級'))
    relevance = clean_val(row.get('相關性關聯'))
    causality = clean_val(row.get('因果鏈節點'))
    evidence_link = clean_val(row.get('物證連結'))
    
    text = f"【照片說明】\n{desc}\n\n"
    text += f"【鑑識細節】\n"
    text += f"空間定位：{loc}\n"
    text += f"物件標的：{obj}\n"
    text += f"狀態情形：{cond}\n"
    text += f"鑑識方法：{method}\n"
    text += f"量化數據：{quant}\n"
    text += f"判斷結論：{finding}\n\n"
    text += f"【四維分析與推論】\n"
    text += f"推論層級：{level}\n"
    text += f"時間軸：{phase}\n"
    text += f"熱區等級：{hotzone}\n"
    text += f"相關性：{relevance}\n"
    text += f"因果節點：{causality}\n"
    text += f"物證連結：{evidence_link}\n"
    
    mapping[filename] = text

print(f"總計載入 {len(mapping)} 筆照片說明資料。")

print("開啟 PowerPoint 應用程式...")
try:
    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
    # 不要顯示視窗，加速處理
    presentation = ppt_app.Presentations.Open(ppt_path, WithWindow=0)
    
    slides_updated = 0
    total_slides = presentation.Slides.Count
    print(f"簡報載入完成，共有 {total_slides} 張投影片。開始比對匯入...")
    
    for slide in presentation.Slides:
        if slide.HasNotesPage:
            for shape in slide.NotesPage.Shapes:
                if shape.Type == 14 and shape.PlaceholderFormat.Type == 2:
                    current_notes = shape.TextFrame.TextRange.Text
                    if not current_notes.strip():
                        continue
                        
                    # 判斷這個 note 裡面是否包含我們有的 filename
                    matched_filename = None
                    for filename in mapping.keys():
                        if filename in current_notes:
                            matched_filename = filename
                            break
                            
                    if matched_filename:
                        # 已經填過的話防呆 (避免重覆疊加)
                        if "【鑑識細節】" not in current_notes:
                            new_notes = current_notes.strip() + "\n\n" + ("="*30) + "\n\n" + mapping[matched_filename]
                            shape.TextFrame.TextRange.Text = new_notes
                            slides_updated += 1
                    break

    # 存檔並關閉
    print(f"完成匯入！共更新了 {slides_updated} 張投影片的備忘稿。")
    presentation.Save()
    presentation.Close()

except Exception as e:
    print(f"PowerPoint 處理失敗: {e}")
finally:
    # 確保 PPT 退出
    try:
        ppt_app.Quit()
    except:
        pass

print("腳本執行結束。")
