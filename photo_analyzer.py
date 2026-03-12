# -*- coding: utf-8 -*-
"""
葉東澔搶奪公危案 - LM Studio 照片分析器 v5 (兩階段穩定版)
策略：
  1. 第一階段 (Vision): 使用 llava-v1.6-vicuna-7b + 336x336 + urllib 獲取基本英文描述 (最穩定)
  2. 第二階段 (Reasoning): 使用 openai/gpt-oss-20b 將英文描述轉為繁體中文鑑識結構化 JSON
"""

import os, json, base64, re, time, io, urllib.request, urllib.error
from pathlib import Path
from dataclasses import dataclass, asdict
from PIL import Image

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

# ─── 設定 ───────────────────────────────────────────────────────────────────
LM_URL      = "http://localhost:1234/v1/chat/completions"
VISION_MOD  = "llava-v1.6-vicuna-7b"
TEXT_MOD    = "openai/gpt-oss-20b"
IMG_SIZE    = 336      # LLaVA 1.6 最佳解析度
TIMEOUT     = 400      # 視覺模型逾時
JSON_TIMEOUT = 120      # 文本模型逾時

PHOTO_DIR   = Path(r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案\照片\iPhone 相片")
OUT_DIR     = Path(r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案")
PROGRESS_F  = OUT_DIR / "photo_analysis_progress.json"
XLSX_OUT    = OUT_DIR / "照片說明表.xlsx"

# ─── 案件文字背景 ───────────────────────────────────────────────────────────
CASE_REPORT_TEXT = """
案由：葉東澔涉嫌重大搶奪及公共危險案（員警用槍）
115年2月20日21時07分，於臺東縣池上鄉忠孝路及忠仁路口，涉嫌人葉東澔（男，民國69年生）酒醉搶奪編號239巡邏車（BLA-9082）往南逃逸。
月眉橋攔截線，員警朝車射擊2發（右側車門彈孔1、跳彈痕1）。
隨後於台9線349.4K處與民車AKP-7165發生A2車禍（3人受傷，葉嫌重傷）。
勘察發現：AKP-7165左前車頭有BLA-9082保桿碎片。
"""

# ─── API 工具 ──────────────────────────────────────────────────────────────
def call_api(payload, timeout):
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(LM_URL, data=data, headers={'Content-Type':'application/json'}, method='POST')
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read())['choices'][0]['message']['content'].strip()

def resize_and_encode(img_path):
    img = Image.open(img_path).convert("RGB")
    img = img.resize((IMG_SIZE, IMG_SIZE), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=85)
    return base64.b64encode(buf.getvalue()).decode("utf-8")

# ─── 主流程 ──────────────────────────────────────────────────────────────────
def main():
    photos = sorted(PHOTO_DIR.glob("*.JPG"))
    total  = len(photos)
    
    if PROGRESS_F.exists():
        with open(PROGRESS_F, "r", encoding="utf-8") as f:
            progress = json.load(f)
    else:
        progress = {}

    print(f"\n{'='*60}")
    print(f"  葉東澔案照片分析器 v5 (Vision {VISION_MOD} + Text {TEXT_MOD})")
    print(f"  共 {total} 張照片   解析度: {IMG_SIZE}px")
    print(f"{'='*60}\n")

    results = []
    
    for idx, p in enumerate(photos, 1):
        seq = f"{idx:02d}"
        name = p.name
        
        if name in progress:
            results.append(progress[name])
            print(f"  [{idx:02d}/{total}] {name} [已跳過]")
            continue

        print(f"  [{idx:02d}/{total}] {name} ...", end=" ", flush=True)
        t0 = time.time()
        
        try:
            # Step 1: Vision (English is most stable)
            b64 = resize_and_encode(str(p))
            vis_payload = {
                'model': VISION_MOD, 'temperature': 0.1, 'max_tokens': 300,
                'messages': [{'role':'user','content':[
                    {'type':'text', 'text':'Describe exactly what is shown in this crime scene photo in detail (especially vehicles, damage, or evidence).'},
                    {'type':'image_url','image_url':{'url':f'data:image/jpeg;base64,{b64}'}}
                ]}]
            }
            visual_en = call_api(vis_payload, TIMEOUT)
            
            # Step 2: Reasoning (Full forensic structure)
            reason_payload = {
                'model': TEXT_MOD, 'temperature': 0.1, 'max_tokens': 1000,
                'messages': [
                    {'role':'system', 'content':'你是一名資深刑事鑑識專家。'},
                    {'role':'user', 'content': f'''案件背景：{CASE_REPORT_TEXT}
照片編號：{seq}
影像內容描述：{visual_en}

請將以上內容轉化為繁體中文結構化 JSON。必須包含：
spatial_location: 空間定位
target_object: 物件標的
condition: 狀態情形
finding: 判斷結論（含否定性）
timeline_phase: 階段(Phase-1~7)
description: 正式報告照片說明（遵循六大核心元素公式）

請直接輸出 JSON，不要 Markdown。'''}
                ]
            }
            json_raw = call_api(reason_payload, JSON_TIMEOUT)
            
            # Clean JSON
            json_match = re.search(r'\{.*\}', json_raw, re.DOTALL)
            data = json.loads(json_match.group(0)) if json_match else {}
            
            res = {
                "photo_id": seq, "filename": name,
                "description": data.get("description", "（請參考影像內容）" + visual_en[:50]),
                "spatial_location": data.get("spatial_location"),
                "target_object": data.get("target_object"),
                "condition": data.get("condition"),
                "finding": data.get("finding"),
                "timeline_phase": data.get("timeline_phase"),
                "raw_visual_en": visual_en
            }
            results.append(res)
            progress[name] = res
            with open(PROGRESS_F, "w", encoding="utf-8") as f:
                json.dump(progress, f, ensure_ascii=False, indent=2)
            print(f"[OK] {time.time()-t0:.0f}s")
            
        except Exception as e:
            print(f"[失敗: {str(e)[:50]}]")
            results.append({"photo_id": seq, "filename": name, "description": "（辨識失敗）", "raw_visual_en": f"Err: {e}"})

    # 生成 Excel
    if HAS_XLSX and results:
        wb = openpyxl.Workbook()
        ws = wb.active; ws.title = "照片說明"
        HEADERS = ["編號","檔名","正式照片說明","空間定位","物件標的","狀態情形","判斷結論","時間軸階段","原始影像解讀(EN)"]
        for c, h in enumerate(HEADERS, 1):
            cell = ws.cell(1, c, h)
            cell.fill = PatternFill("solid", fgColor="1A3A5C"); cell.font = Font(bold=True, color="FFFFFF")
        for ri, r in enumerate(results, 2):
            vals = [r.get("photo_id"), r.get("filename"), r.get("description"), r.get("spatial_location"), 
                    r.get("target_object"), r.get("condition"), r.get("finding"), r.get("timeline_phase"), r.get("raw_visual_en")]
            for ci, v in enumerate(vals, 1):
                # Fix: Handle dict/list objects that openpyxl cannot write directly
                if isinstance(v, (dict, list)):
                    v = json.dumps(v, ensure_ascii=False, indent=2)
                ws.cell(ri, ci, v).alignment = Alignment(vertical="top", wrap_text=True)
        wb.save(XLSX_OUT)
        print(f"\n✅ Excel 已生成: {XLSX_OUT}")

if __name__ == "__main__":
    main()
