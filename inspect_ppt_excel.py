import pandas as pd
import win32com.client
import os
import json

base_dir = r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案"
ppt_path = os.path.join(base_dir, "1150223-滙入照片.pptm")
excel_1 = os.path.join(base_dir, "照片說明表.xlsx")
excel_2 = os.path.join(base_dir, "nikon照片說明表_v6.xlsx")

print("--- EXCEL 1 ---")
try:
    df1 = pd.read_excel(excel_1)
    print("Columns:", list(df1.columns))
    print("Row 1 dict:", df1.iloc[0].to_dict())
except Exception as e:
    print("Err reading Excel 1:", e)

print("\n--- EXCEL 2 ---")
try:
    df2 = pd.read_excel(excel_2)
    print("Columns:", list(df2.columns))
    print("Row 1 dict:", df2.iloc[0].to_dict())
except Exception as e:
    print("Err reading Excel 2:", e)

print("\n--- PPTM NOTES ---")
try:
    ppt_app = win32com.client.Dispatch("PowerPoint.Application")
    # ppt_app.Visible = True # Ensure powerpoint runs
    # MsoTriState: msoFalse = 0, msoTrue = -1, msoCTrue = 1
    presentation = ppt_app.Presentations.Open(ppt_path, WithWindow=0)
    
    count = 0
    for slide in presentation.Slides:
        if slide.HasNotesPage:
            for shape in slide.NotesPage.Shapes:
                if shape.Type == 14 and shape.PlaceholderFormat.Type == 2:
                    notes = shape.TextFrame.TextRange.Text
                    print(f"Slide {slide.SlideIndex} Notes: {repr(notes.strip())}")
                    count += 1
                    break
        if count >= 10:
            break
    presentation.Close()
except Exception as e:
    print("Err reading PPTM:", e)

# Quit Powerpoint to avoid dangling instances
try:
    ppt_app.Quit()
except:
    pass
