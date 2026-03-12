# -*- coding: utf-8 -*-
"""
葉東澔案 Nikon 照片分析器 v6.1 (nikon相片專用)
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
照片來源：DSC_9xxx.JPG，196 張 Nikon 相機照片
輸出路徑：1150221-葉東澔搶奪-公危案\
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
"""

import os, json, base64, re, time, io, urllib.request, urllib.error
from pathlib import Path
from PIL import Image
from enum import Enum
from dataclasses import dataclass, field, asdict
from typing import Optional

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

# ══════════════════════════════════════════════════════════════
# 🔧 案件設定區（nikon 版）
# ══════════════════════════════════════════════════════════════

CASE_NAME = "葉東澔涉嫌重大搶奪及公共危險案（員警用槍）- Nikon 採證照片組"

PHOTO_DIR = Path(r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案\nikon_compressed")
OUT_DIR   = Path(r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案")

CASE_REPORT_TEXT = """
案由：葉東澔涉嫌重大搶奪及公共危險案（員警用槍）
115年2月20日21時07分，於臺東縣池上鄉忠孝路及忠仁路口，涉嫌人葉東澔（男，民國69年生）
酒醉搶奪編號239巡邏車（BLA-9082）往南逃逸。
月眉橋攔截線，員警朝車射擊2發（右側車門彈孔1、跳彈痕1）。
隨後於台9線349.4K處與民車AKP-7165發生A2車禍（3人受傷，葉嫌重傷）。
AKP-7165左前車頭有BLA-9082保桿碎片（物證關鍵）。
本組為 Nikon 相機拍攝（DSC_9xxx），為鑑識科現場細節採證照片。
物證清單：C01方向盤棉棒、C02車門把手棉棒、C03指紋照片、C04彈孔照片、
           C05跳彈痕照片、C06保桿碎片、C07口腔棉棒、C08十指紋卡、
           C09用槍示意圖、C10現場照片
"""

PHASES_DEFINITION = """
Phase-1 搶奪發生  | 115/2/20 21:07 | 葉東澔酒醉搶奪 BLA-9082
Phase-2 追逐中    | 21:07～攔截前  | 台9線南向逃逸
Phase-3 月眉橋攔截 | 攔截時點      | 員警用槍（2發），彈孔形成
Phase-4 持續逃逸  | 攔截後～事故前 | 帶傷繼續逃逸
Phase-5 A2 事故   | 22:21          | 與 AKP-7165 正面碰撞，3人受傷
Phase-6 現場勘察  | 115/2/21       | 鑑識科採證，Nikon 照片拍攝
Phase-7 後續鑑定  | 送驗期間       | DNA、指紋、彈道鑑定中
"""

# ══════════════════════════════════════════════════════════════
# 🔧 API 設定
# ══════════════════════════════════════════════════════════════

LM_URL        = "http://localhost:1234/v1/chat/completions"
VISION_MOD    = "llava-v1.6-vicuna-7b"
TEXT_MOD      = "openai/gpt-oss-20b"
IMG_SIZE      = 336
TIMEOUT       = 900      # Nikon 大圖需更長推理時間（最大嘗試值 900s）
JSON_TIMEOUT  = 150      # 文字階段也小幅調高
TEMPERATURE   = 0.1

# Nikon 專用輸出檔
PROGRESS_F    = OUT_DIR / "nikon_analysis_progress.json"
XLSX_OUT      = OUT_DIR / "nikon照片說明表_v6.xlsx"
PHOTO_EXTS    = ["*.JPG", "*.jpg", "*.JPEG", "*.jpeg", "*.NEF", "*.nef"]

# ══════════════════════════════════════════════════════════════
# 資料結構
# ══════════════════════════════════════════════════════════════

class InferenceLevel(str, Enum):
    L1_CERTAIN  = "L1_CERTAIN"
    L2_PROBABLE = "L2_PROBABLE"
    L3_POSSIBLE = "L3_POSSIBLE"

@dataclass
class SixElements:
    spatial_location:  Optional[str] = None
    target_object:     Optional[str] = None
    condition:         Optional[str] = None
    forensic_method:   Optional[str] = None
    quantitative_data: Optional[str] = None
    finding:           Optional[str] = None

@dataclass
class FourFrameworks:
    timeline_phase:  Optional[str] = None
    hotzone_level:   Optional[str] = None
    relevance_link:  Optional[str] = None
    causality_node:  Optional[str] = None

@dataclass
class PhotoResult:
    photo_id:        str = ""
    filename:        str = ""
    description:     str = ""
    elements:        SixElements    = field(default_factory=SixElements)
    framework:       FourFrameworks = field(default_factory=FourFrameworks)
    inference_level: str = InferenceLevel.L1_CERTAIN
    evidence_link:   Optional[str] = None
    raw_visual_en:   str = ""

    def to_dict(self):
        return {
            "photo_id":        self.photo_id,
            "filename":        self.filename,
            "description":     self.description,
            "elements":        asdict(self.elements),
            "framework":       asdict(self.framework),
            "inference_level": self.inference_level,
            "evidence_link":   self.evidence_link,
            "raw_visual_en":   self.raw_visual_en
        }

# ══════════════════════════════════════════════════════════════
# API 工具
# ══════════════════════════════════════════════════════════════

def call_api(payload: dict, timeout: int) -> str:
    data = json.dumps(payload).encode('utf-8')
    req = urllib.request.Request(
        LM_URL, data=data,
        headers={'Content-Type': 'application/json'},
        method='POST'
    )
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read())['choices'][0]['message']['content'].strip()

def resize_and_encode(img_path: str) -> str:
    img = Image.open(img_path).convert("RGB")
    img = img.resize((IMG_SIZE, IMG_SIZE), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=85)
    return base64.b64encode(buf.getvalue()).decode("utf-8")

def extract_json(raw: str) -> dict:
    match = re.search(r'\{.*\}', raw, re.DOTALL)
    if match:
        try:
            return json.loads(match.group(0))
        except json.JSONDecodeError:
            pass
    return {}

# ══════════════════════════════════════════════════════════════
# 提示詞（整合六大元素 + 四維分析 + 三層推論 v2.0）
# ══════════════════════════════════════════════════════════════

def build_vision_prompt(b64: str) -> dict:
    """Stage 1：視覺辨識（7段結構英文輸出）"""
    return {
        'model': VISION_MOD,
        'temperature': TEMPERATURE,
        'max_tokens': 350,
        'messages': [{'role': 'user', 'content': [
            {'type': 'text', 'text': (
                "You are a forensic crime scene investigator. Analyze this photograph with precision.\n\n"
                "Provide a structured observation in English with these 7 sections:\n\n"
                "SCENE: [Environment - road/indoor/outdoor/vehicle interior/close-up]\n"
                "SUBJECT: [Primary subject - vehicle type/color/plate, object, body part, document]\n"
                "DAMAGE: [Damage - location, severity, type: bullet hole/crumple/scratch/deformation]\n"
                "EVIDENCE: [Forensic items - bullet holes, fragments, blood, ruler/scale, evidence tags]\n"
                "PERSONNEL: [People present and their activities (measuring/photographing/none)]\n"
                "QUANTITATIVE: [Measurements - ruler readings, distances, counts, dimensions visible]\n"
                "NEGATIVES: [What is NOT present - no fire, no blood, no other vehicles, no persons]\n\n"
                "Rules:\n"
                "- One concise sentence per section\n"
                "- If nothing to report for a section: write 'None observed'\n"
                "- Do NOT speculate beyond visible evidence\n"
                "- NEGATIVES section is critically important for forensic exclusion"
            )},
            {'type': 'image_url', 'image_url': {'url': f'data:image/jpeg;base64,{b64}'}}
        ]}]
    }

def build_reasoning_prompt(seq: str, visual_en: str) -> dict:
    """Stage 2：推理結構化（繁中 JSON，六大元素+四維+三層）"""
    system_msg = "你是一名資深刑事鑑識專家，撰寫符合警察機關規範的現場勘察採證報告。"
    user_msg = f"""你的任務是為「{CASE_NAME}」第 {seq} 號照片生成結構化鑑識 JSON。

【案件背景】
{CASE_REPORT_TEXT}

【案件時間軸定義】
{PHASES_DEFINITION}

【本張照片 AI 視覺描述（英文 7 段結構）】
{visual_en}

【六大核心元素公式（必須盡可能包含）】
[空間定位] + [物件/標的] + [狀態/情形] + [鑑識方法] + [量化數據] + [判斷結論]

【四維分析（生成時在心中完成，結果寫入 framework）】
1. 時間軸：此照片屬於哪個 Phase？（參照時間軸定義，Nikon 照片多屬 Phase-6 現場勘察）
2. 熱區：核心熱區（彈孔/碰撞核心/生物跡證）、次級區域（車輛外觀/道路）、排除區域？
3. 相關性：與哪個物證（C01~C10）或哪個事件直接關聯？
4. 因果：在「酒醉→搶車→逃逸→用槍→肇禍」因果鏈的哪個節點？

【三層次推論規則】
- L1_CERTAIN（客觀可量測事實）→ 直接寫入 description
- L2_PROBABLE（高度推斷）→ description 使用「研判」「推斷」詞語
- L3_POSSIBLE（保留推論）→ 僅寫入 finding，標注「（保留推論）」，絕不寫入 description

【輸出 JSON 格式（直接輸出，不要加任何說明）】
{{
  "photo_id": "{seq}",
  "description": "30-80字正式照片說明，依六大元素公式撰寫，否定性判斷優先",
  "elements": {{
    "spatial_location": "具體地點（路名/里程/房間/車輛部位）",
    "target_object": "主要拍攝對象（車種/車號/物件名稱/部位）",
    "condition": "客觀狀態（損壞程度、形態、位置關係）",
    "forensic_method": "採證方法（量尺測量/攝影記錄/比對法/打光法），若無則 null",
    "quantitative_data": "量化數據（公分/數量/里程/編號），若無則 null",
    "finding": "正面及否定性判斷結論。優先記錄「未發現XXX」等排除性事實"
  }},
  "framework": {{
    "timeline_phase": "Phase-N（說明）",
    "hotzone_level": "核心熱區 / 次級區域 / 排除區域",
    "relevance_link": "關聯物證編號如C04或事件說明",
    "causality_node": "因果鏈節點，如「員警用槍驗證」「A2事故現場」"
  }},
  "inference_level": "L1_CERTAIN",
  "evidence_link": "對應採證清單物證編號（C01~C10），或 null"
}}"""

    return {
        'model': TEXT_MOD,
        'temperature': TEMPERATURE,
        'max_tokens': 1000,
        'messages': [
            {'role': 'system', 'content': system_msg},
            {'role': 'user',   'content': user_msg}
        ]
    }

# ══════════════════════════════════════════════════════════════
# 主流程
# ══════════════════════════════════════════════════════════════

def get_all_photos(photo_dir: Path) -> list:
    photos = []
    for ext in PHOTO_EXTS:
        photos.extend(photo_dir.rglob(ext))
    return sorted(set(photos))

def process_photo(idx: int, total: int, p: Path, seq: str, progress: dict) -> Optional[dict]:
    name = p.name
    if name in progress:
        print(f"  [{seq}/{total:03d}] {name} [已跳過]")
        return progress[name]

    print(f"  [{seq}/{total:03d}] {name} ...", end=" ", flush=True)
    t0 = time.time()
    try:
        b64       = resize_and_encode(str(p))
        visual_en = call_api(build_vision_prompt(b64), TIMEOUT)
        json_raw  = call_api(build_reasoning_prompt(seq, visual_en), JSON_TIMEOUT)
        data      = extract_json(json_raw)

        el = data.get("elements", {}) or {}
        fw = data.get("framework", {}) or {}
        result = PhotoResult(
            photo_id        = seq,
            filename        = name,
            description     = data.get("description", f"（照片{seq}）{visual_en[:40]}"),
            elements        = SixElements(**{k: el.get(k) for k in SixElements.__dataclass_fields__}),
            framework       = FourFrameworks(**{k: fw.get(k) for k in FourFrameworks.__dataclass_fields__}),
            inference_level = data.get("inference_level", "L1_CERTAIN"),
            evidence_link   = data.get("evidence_link"),
            raw_visual_en   = visual_en
        )
        elapsed = time.time() - t0
        print(f"[OK] {elapsed:.0f}s")
        return result.to_dict()

    except Exception as e:
        print(f"[失敗: {str(e)[:60]}]")
        return {"photo_id": seq, "filename": name, "description": "（辨識失敗）", "raw_visual_en": str(e)}

def save_xlsx(results: list):
    if not HAS_XLSX or not results:
        return
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Nikon照片說明_v6"
    headers = ["編號","檔名","正式照片說明","推論層級",
               "空間定位","物件標的","狀態情形","鑑識方法","量化數據","判斷結論",
               "時間軸Phase","熱區等級","相關性關聯","因果鏈節點","物證連結","原始英文描述"]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c, h)
        cell.fill = PatternFill("solid", fgColor="1A3A5C")
        cell.font = Font(bold=True, color="FFFFFF", size=11)
    for ri, r in enumerate(results, 2):
        el = r.get("elements") or {}
        fw = r.get("framework") or {}
        if isinstance(el, str):
            try: el = json.loads(el)
            except: el = {}
        if isinstance(fw, str):
            try: fw = json.loads(fw)
            except: fw = {}
        vals = [
            r.get("photo_id"), r.get("filename"), r.get("description"), r.get("inference_level"),
            el.get("spatial_location"), el.get("target_object"), el.get("condition"),
            el.get("forensic_method"), el.get("quantitative_data"), el.get("finding"),
            fw.get("timeline_phase"), fw.get("hotzone_level"),
            fw.get("relevance_link"), fw.get("causality_node"),
            r.get("evidence_link"), r.get("raw_visual_en")
        ]
        for ci, v in enumerate(vals, 1):
            if isinstance(v, (dict, list)):
                v = json.dumps(v, ensure_ascii=False, indent=2)
            ws.cell(ri, ci, v).alignment = Alignment(vertical="top", wrap_text=True)
    col_widths = [8, 20, 50, 14, 20, 20, 25, 15, 15, 30, 14, 12, 25, 25, 12, 40]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(XLSX_OUT)
    print(f"\n✅ Excel 已生成: {XLSX_OUT}")

def main():
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    photos = get_all_photos(PHOTO_DIR)
    total  = len(photos)

    progress = {}
    if PROGRESS_F.exists():
        with open(PROGRESS_F, "r", encoding="utf-8") as f:
            raw = json.load(f)
        # 過濾掉「辨識失敗」的紀錄，讓失敗項目重新分析
        progress = {k: v for k, v in raw.items()
                    if "（辨識失敗）" not in v.get("description", "")}
        skipped = len(raw) - len(progress)
        if skipped:
            print(f"  ⚠️  清除 {skipped} 筆失敗紀錄，將重新分析")

    print(f"\n{'='*70}")
    print(f"  {CASE_NAME}")
    print(f"  照片分析器 v6.1 (六大元素 + 四維分析 + 三層推論)")
    print(f"  共 {total} 張 Nikon 照片  解析度: {IMG_SIZE}px")
    print(f"  目錄: {PHOTO_DIR}")
    print(f"  已完成: {len(progress)}/{total}")
    print(f"{'='*70}\n")

    results = []
    for idx, p in enumerate(photos, 1):
        seq = f"{idx:03d}"
        name = p.name
        if name in progress:
            results.append(progress[name])
            print(f"  [{seq}/{total:03d}] {name} [已跳過]")
            continue
        result = process_photo(idx, total, p, seq, progress)
        if result:
            results.append(result)
            progress[name] = result
            with open(PROGRESS_F, "w", encoding="utf-8") as f:
                json.dump(progress, f, ensure_ascii=False, indent=2)
        # GPU 冷卻延遲（讓 LM Studio 釋放記憶體後再處理下一張）
        if idx < total:
            print(f"  ⏳ GPU 冷卻 20s ...", end="\r", flush=True)
            time.sleep(20)

    save_xlsx(results)
    success = sum(1 for r in results if "（辨識失敗）" not in r.get("description", ""))
    failed  = total - success
    print(f"\n📊 完成：{success}/{total} 成功，{failed} 失敗")
    print(f"📄 進度檔：{PROGRESS_F}")
    print(f"📊 Excel：{XLSX_OUT}")

if __name__ == "__main__":
    main()
