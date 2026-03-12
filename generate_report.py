
# -*- coding: utf-8 -*-
"""
生成葉東澔搶奪-公危案現場勘察報告 (DOCX)
依據：
  - 通用型提示詞（黃鉦華版）六段式結構
  - 模版：1140708證物處理報告書2-黃鉦驊涉嫌公危及妨害公務案.docx
  - 本案資料：分局卷宗、採證初報/續報、交通事故報告
"""

import docx
from docx import Document
from docx.shared import Pt, Cm, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy

OUTPUT = r'D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案\葉東澔涉搶奪及公共危險案_現場勘察採證報告.docx'

def set_font(run, name='標楷體', size=12, bold=False, color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        run.font.color.rgb = RGBColor(*color)
    # 設定東亞字體
    r = run._r
    rPr = r.get_or_add_rPr()
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(qn('w:eastAsia'), name)
    rPr.insert(0, rFonts)

def add_heading(doc, text, level=1, center=False):
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_font(run, size=16 if level == 0 else 14 if level == 1 else 12, bold=True)
    return p

def add_body(doc, text, indent=False):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.first_line_indent = Cm(0.74)
    run = p.add_run(text)
    set_font(run, size=12)
    return p

def add_table(doc, headers, rows):
    table = doc.add_table(rows=1+len(rows), cols=len(headers))
    table.style = 'Table Grid'
    # 表頭
    hdr_cells = table.rows[0].cells
    for i, h in enumerate(headers):
        hdr_cells[i].text = h
        for run in hdr_cells[i].paragraphs[0].runs:
            set_font(run, bold=True, size=11)
    # 資料列
    for ri, row_data in enumerate(rows):
        row_cells = table.rows[ri+1].cells
        for ci, val in enumerate(row_data):
            row_cells[ci].text = str(val)
            for run in row_cells[ci].paragraphs[0].runs:
                set_font(run, size=11)
    return table

# ============================
# 建立文件
# ============================
doc = Document()

# 頁面設定
section = doc.sections[0]
section.page_height = Cm(29.7)
section.page_width = Cm(21.0)
section.left_margin = Cm(2.5)
section.right_margin = Cm(2.5)
section.top_margin = Cm(2.5)
section.bottom_margin = Cm(2.5)

# ============================
# 標題
# ============================
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('臺東縣警察局鑑識科證物採證報告')
set_font(r, size=18, bold=True)

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('（刑案現場勘察採證報告）')
set_font(r, size=14, bold=True)

doc.add_paragraph()

# ============================
# 壹、案由
# ============================
add_heading(doc, '壹、案由', level=1)
add_body(doc, '案由：葉東澔涉嫌重大搶奪及公共危險案（員警用槍）', indent=True)
doc.add_paragraph()

# ============================
# 貳、案情概述
# ============================
add_heading(doc, '貳、案情概述', level=1)

add_heading(doc, '（一）案件發生經過', level=2)
add_body(doc, (
    '115年2月20日21時07分許，於臺東縣池上鄉忠孝路及忠仁路口，涉嫌人葉東澔（男，民國69年11月9日生，'
    '身分證字號：V120888929，現住：臺北市內湖區西康里16鄰內湖路一段91巷24弄13號2樓）酒醉狀態下，'
    '趁本局關山分局員警獲報前往處理渠路倒事件之際，徒手搶奪尚在發動、未熄火之關山分局池上分駐所'
    '編號239巡邏車（車號：BLA-9082，廠牌：TOYOTA，1987cc，110年出廠，車主：臺東縣警察局）後，'
    '駕車向南逃逸。'
), indent=True)

add_body(doc, (
    '關山分局隨即通報各單位攔截，於關山鎮月眉橋路段設置攔截哨位，涉嫌人葉東澔強行衝撞攔截線後，'
    '執勤員警依法朝遭搶之巡邏車（BLA-9082）射擊2發（研判擊發2次，警車右側車門發現彈孔1處及疑似跳彈'
    '痕跡1處，與員警用槍情形相符）。'
), indent=True)

add_body(doc, (
    '涉嫌人葉東澔隨後沿台9線往南逃逸，於115年2月20日22時21分許，在臺東縣卑南鄉台9線349.4公里處，'
    '跨越雙黃線衝入對向車道，與民眾陳柏欣（男）駕駛車號AKP-7165號自小客車（附載乘客吳政曄〔女〕）'
    '發生A2交通事故，造成葉東澔、陳柏欣、吳政曄3人受傷（葉東澔傷及第2至7肋骨斷裂、肝臟撕裂傷，'
    '重傷，送臺東馬偕醫院加護病房急救），並為警方攔獲。'
), indent=True)

add_body(doc, (
    '全案由關山分局依搶奪及公共危險罪等罪嫌受理偵辦，並報案至本局鑑識科支援勘察採證，以釐清犯罪'
    '事實、蒐集相關證物，俾供司法機關偵審參考。'
), indent=True)

add_heading(doc, '（二）涉嫌人基本資料', level=2)
tbl = add_table(doc,
    ['項目', '內容'],
    [
        ['姓名', '葉東澔'],
        ['性別', '男'],
        ['出生日期', '民國69年11月9日'],
        ['身分證字號', 'V120888929'],
        ['現住地', '臺北市內湖區西康里16鄰內湖路一段91巷24弄13號2樓'],
        ['聯絡電話', '0903-667101'],
        ['教育程度', '高職肄業'],
        ['前科紀錄', '查有不能安全駕駛刑案紀錄'],
        ['幫派背景', '無'],
    ]
)

add_heading(doc, '（三）被害人基本資料', level=2)
tbl2 = add_table(doc,
    ['身分', '姓名', '性別', '出生日期', '身分證字號', '現住址', '聯絡電話', '傷亡情形'],
    [
        ['受傷（搶奪被害）', '臺東縣警察局', '－', '－', '－', '（機關）', '－', '巡邏車BLA-9082遭搶奪'],
        ['受傷（車禍）', '陳柏欣', '男', '民國65年5月24日', 'A120677268', '新北市汐止區大同路二段269號9樓之6', '0916-984982', '受傷（A2）'],
        ['受傷（車禍）', '吳政曄', '女', '民國70年2月9日', 'Q223020533', '新北市汐止區大同路二段269號9樓之6', '0976-547456', '受傷（A2）'],
    ]
)
doc.add_paragraph()

# ============================
# 參、勘察時間、地點及勘察人員
# ============================
add_heading(doc, '參、勘察時間、地點及勘察人員', level=1)
add_body(doc, '勘察時間：115年2月21日', indent=True)
add_body(doc, '勘察地點：關山分局月眉橋員警用槍現場、遭搶巡邏車停放地點、台9線349.4K車禍現場、本局鑑識科實驗室', indent=True)
add_body(doc, '勘察人員：科長林正倫（指揮）、鑑識人員（照相、採證、紀錄）', indent=True)
doc.add_paragraph()

# ============================
# 肆、勘察目的
# ============================
add_heading(doc, '肆、勘察目的', level=1)
add_body(doc, (
    '本次勘察目的如下：'
    '（一）蒐集涉嫌人葉東澔搶奪巡邏車之犯罪跡證，包含車輛接觸痕、生物跡證等；'
    '（二）檢視遭搶巡邏車BLA-9082之員警用槍彈孔、跳彈痕跡，以釐清員警用槍情形；'
    '（三）模擬員警用槍現場位置，建立現場示意圖；'
    '（四）比對被撞民車AKP-7165與巡邏車之接觸痕跡，確認碰撞事實；'
    '（五）蒐集送鑑相關跡證，俾供司法機關偵審參考。'
), indent=True)
doc.add_paragraph()

# ============================
# 伍、勘察情形（四維分析整合）
# ============================
add_heading(doc, '伍、勘察情形', level=1)

add_heading(doc, '一、時間軸重建', level=2)
tbl_time = add_table(doc,
    ['時間', '地點', '事件'],
    [
        ['115年2月20日 21:07', '臺東縣池上鄉忠孝及忠仁路口', '葉東澔酒醉路倒，員警到場處理；葉嫌乘隙搶奪編號239巡邏車（BLA-9082）往南逃逸'],
        ['115年2月20日 21:07～22:00（推估）', '台9線關山往臺東方向', '葉嫌駕搶奪之巡邏車逃逸；關山分局通報攔截'],
        ['115年2月20日 (案發後，時間待查)', '關山鎮月眉橋路段', '執勤員警於月眉橋攔截，葉嫌衝撞攔截線；員警依法朝巡邏車射擊2發'],
        ['115年2月20日 22:21', '臺東縣卑南鄉台9線349.4K', '葉嫌跨越雙黃線衝入對向，與陳柏欣車（附乘吳政曄）發生A2事故；3人受傷'],
        ['115年2月20日 22:21後', '台9線349.4K現場', '警方攔獲葉嫌，送臺東馬偕醫院加護病房（重傷）'],
        ['115年2月21日 01:06', '關山分局', '電話初報；關山分局偵查隊小隊長李彥龍通報'],
        ['115年2月21日 01:25', '臺東縣關山鎮中正路27號', '案件正式報案'],
        ['115年2月21日', '鑑識科人員勘察', '本局鑑識科支援勘察採證，檢視遭搶巡邏車及現場跡證'],
    ]
)

add_heading(doc, '二、熱區分析', level=2)
add_heading(doc, '（一）主要犯罪熱區', level=3)
add_body(doc, '【搶奪現場】臺東縣池上鄉忠孝及忠仁路口（道路）：', indent=True)
add_body(doc, '  - 葉嫌搶奪巡邏車BLA-9082之核心地點，員警到場處理路倒事件後遭乘隙搶車。')
add_body(doc, '  - 可能殘留葉嫌手部接觸生物跡證（方向盤、車門把手等）。')

add_body(doc, '【員警用槍現場】臺東縣關山鎮月眉橋路段：', indent=True)
add_body(doc, '  - 員警依法朝巡邏車射擊2發之位置。')
add_body(doc, '  - 現場模擬示意圖：黑色車輛為遭搶巡邏車，三角形標示為開槍員警站立處（位於遭搶車輛右後方）。')
add_body(doc, '  - 遭搶巡邏車右側車門發現彈孔1處及疑似跳彈痕跡1處，研判員警擊發2次。')

add_heading(doc, '（二）次要關聯區域', level=3)
add_body(doc, '【A2事故現場】臺東縣卑南鄉台9線349.4K：', indent=True)
add_body(doc, '  - 葉嫌衝入對向車道後發生交通事故，車輛最終停止地點。')
add_body(doc, '  - 被撞民車（AKP-7165）左前車頭發現巡邏車前車頭保桿碎片，可與同款警車對照比對，確認係遭搶巡邏車所撞。')

add_heading(doc, '三、相關性分析', level=2)
add_body(doc, '（一）人員關聯性：', indent=True)
add_body(doc, '  - 涉嫌人葉東澔：直接犯罪行為人，搶奪巡邏車並拒捕逃逸。')
add_body(doc, '  - 員警（池上分駐所）：被搶奪巡邏車之所屬員警，於月眉橋依法開槍。')
add_body(doc, '  - 被害人陳柏欣、吳政曄：無辜第三人，因葉嫌逃逸衝入對向車道而受傷。')
add_body(doc, '（二）物證關聯性：', indent=True)
add_body(doc, '  - 巡邏車BLA-9082（遭搶車輛）：右側車門彈孔1、跳彈痕1，確認員警用槍事實。')
add_body(doc, '  - 被撞民車AKP-7165：左前車頭發現巡邏車保桿碎片，確認碰撞關聯。')
add_body(doc, '（三）時空關聯性：', indent=True)
add_body(doc, '  - 搶奪現場（池上）→月眉橋攔截（關山）→349K事故（卑南），三點呈台9線南向逃逸路線，時序連貫，犯罪事實清晰。')

add_heading(doc, '四、因果關係分析', level=2)
add_body(doc, '（一）直接因果關係：', indent=True)
add_body(doc, '  - 葉嫌酒醉（不能安全駕駛）→ 判斷力嚴重受損 → 搶奪巡邏車 → 拒捕逃逸 → 衝撞攔截 → 肇生A2事故。')
add_body(doc, '  - 員警用槍（月眉橋）：研判係依警械使用條例合法射擊，與遭搶巡邏車右側彈孔痕跡相符（直接因果）。')
add_body(doc, '（二）間接因果關係：', indent=True)
add_body(doc, '  - 葉嫌查有不能安全駕駛刑案前科，顯示有慣性酒駕風險，致本案發生之間接因素。')
add_body(doc, '（三）預防性因果分析：', indent=True)
add_body(doc, '  - 建議加強酒醉路倒案件處置程序，避免嫌犯乘隙搶奪公務車輛；並完善巡邏車防盜設施。')

add_heading(doc, '五、採證情形詳述', level=2)
add_body(doc, '一、勘察遭搶巡邏車BLA-9082：', indent=True)
add_body(doc, '    以全面檢視方式，針對車輛各接觸面（方向盤、車門把手、排檔桿等）進行生物跡證採集；採用打光法及影像加強法進行潛在指紋檢視；另以鉛銅試劑檢視右側車門彈孔及跳彈痕跡。')
add_body(doc, '    發現：')
add_body(doc, '    ① 右側車門彈孔1處、疑似跳彈痕跡1處，研判員警擊發2次，與現場員警用槍情形相符。（如照片編號：詳附件）')
add_body(doc, '    ② 車輛各接觸面採集生物跡證，予以編號保存送刑事局鑑定。')

add_body(doc, '二、被撞民車AKP-7165左前車頭比對：', indent=True)
add_body(doc, '    於被撞民車AKP-7165左前車頭發現疑似巡邏車前車頭保桿碎片，以同款警車對照確認吻合。（如照片編號：詳附件）')

add_body(doc, '三、員警用槍現場模擬：', indent=True)
add_body(doc, '    於關山月眉橋現場製作員警用槍模擬示意圖。示意圖中黑色車輛為遭搶巡邏車，三角形標示為開槍員警站立處（位於遭搶車輛右後方），與現場跡證（彈孔位置）相符。（如附件示意圖）')

add_body(doc, '四、A2車禍現場勘察：', indent=True)
add_body(doc, '    於台9線349.4K事故現場，記錄現場道路全景、兩車損害情形（照片編號1至31），確認葉嫌跨越雙黃線衝入對向車道之事故型態。天候：晴，有照明且開啟，速限60公里/小時，路段：省道，一般車道，無號誌。')
doc.add_paragraph()

# ============================
# 陸、採獲證物情形
# ============================
add_heading(doc, '陸、採獲證物情形', level=1)
tbl_evidence = add_table(doc,
    ['編號', '證物名稱', '數量', '採取位置', '處理情形', '備註'],
    [
        ['C01', '棉棒（方向盤）', '1枝', 'BLA-9082駕駛座方向盤', '拍照紀錄', '送刑事局鑑驗'],
        ['C02', '棉棒（車門把手）', '1枝', 'BLA-9082車門把手', '拍照紀錄', '送刑事局鑑驗'],
        ['C03', '指紋照片', '1式', 'BLA-9082車內接觸面', '打光法/影像加強', '送刑事局鑑驗'],
        ['C04', '彈孔照片', '1式', 'BLA-9082右側車門', '拍照紀錄', '佐證員警用槍'],
        ['C05', '跳彈痕跡照片', '1式', 'BLA-9082右側車門', '拍照紀錄', '佐證員警用槍'],
        ['C06', '保桿碎片', '若干', 'AKP-7165左前車頭', '拍照紀錄/採集', '與同款巡邏車對照'],
        ['C07', '口腔棉棒', '3枝', '涉嫌人葉東澔檢體', '採集送驗', '送刑事局鑑驗'],
        ['C08', '十指紋卡', '1張', '涉嫌人葉東澔', '採集送驗', '送刑事局鑑驗'],
        ['C09', '員警用槍現場示意圖', '1份', '月眉橋現場', '模擬製作', '附件存查'],
        ['C10', '現場照片', '1式', '各勘察地點', '數位拍照', '附件存查'],
    ]
)
doc.add_paragraph()

# ============================
# 柒、分析研判及建議
# ============================
add_heading(doc, '柒、分析研判及建議', level=1)

add_heading(doc, '一、犯罪事實認定', level=2)
add_body(doc, (
    '依據分局卷宗及採證結果，涉嫌人葉東澔於115年2月20日21時07分許，於臺東縣池上鄉忠孝及忠仁路口，'
    '酒醉狀態下搶奪臺東縣警察局關山分局池上分駐所編號239巡邏車（BLA-9082），觸犯刑法第325條搶奪罪；'
    '嗣後駕車逃逸，拒捕衝撞攔截線，觸犯刑法第185條公共危險罪；於台9線349.4K肇事，造成3人受傷，'
    '刑事與行政責任均應予追究。'
), indent=True)

add_heading(doc, '二、員警用槍情形研判', level=2)
add_body(doc, (
    '一、遭搶巡邏車BLA-9082右側車門發現彈孔1處及疑似跳彈痕跡1處，與員警陳稱於月眉橋攔截時朝車輛'
    '射擊2發之情形相符，研判員警確實擊發2次。'
), indent=True)
add_body(doc, (
    '二、員警用槍模擬示意圖顯示，開槍員警站立處位於遭搶車輛右後方，符合警械使用條例第4條「為保護'
    '自己或第三人生命安全或身體自由之必要」及第6條「追捕逃逸之人犯或逮捕依法應逮捕之人」之合法用槍要件，'
    '惟最終認定仍需配合正式行政調查程序。'
), indent=True)

add_heading(doc, '三、證據鏈完整性評估', level=2)
add_body(doc, (
    '現有證據鏈：搶奪現場（目擊員警、監視器） → 遭搶巡邏車跡證（彈孔、生物跡證） → '
    '被撞民車保桿碎片（與巡邏車吻合） → 涉嫌人DNA/指紋比對（待鑑定） → 事故現場（車禍A2報告）。'
    '物證清晰，人員關聯明確，證據鏈基本完整，惟DNA比對結果尚待刑事警察局出具鑑定報告。'
), indent=True)

add_heading(doc, '四、後續建議事項', level=2)
add_body(doc, '（一）建請持續追蹤送鑑證物（C01至C03、C07、C08）之DNA及指紋鑑定進度，俟鑑定結果完成後再行函知承辦單位關山分局參辦。', indent=True)
add_body(doc, '（二）建請關山分局依警械使用條例相關規定，補齊員警用槍案行政調查報告，並函送本局鑑識科備查。', indent=True)
add_body(doc, '（三）如有其他相關證物或線索發現，請即時通知本科協助處理。', indent=True)
add_body(doc, '（四）建議傷者陳柏欣、吳政曄就醫療費用依法向涉嫌人追償，並由承辦分局協助辦理相關賠償事宜。', indent=True)
doc.add_paragraph()

# ============================
# 捌、附件清單
# ============================
add_heading(doc, '捌、附件清單', level=1)
items = [
    '1. 重大刑案通報單 1份',
    '2. 遭搶巡邏車BLA-9082採證照片 1式',
    '3. 員警用槍彈孔及跳彈痕跡照片 1式',
    '4. 員警用槍現場模擬示意圖 1份',
    '5. A2交通事故現場全景照片 31張（照片編號1-31）',
    '6. A2道路交通事故現場圖 1份',
    '7. A2道路交通事故調查報告表（一）（二）各1份',
    '8. 被撞民車AKP-7165保桿碎片比對照片 1式',
    '9. 採獲証物清單明細表 1份',
    '10. 本報告書正本 1份',
]
for item in items:
    add_body(doc, item, indent=True)
doc.add_paragraph()

# ============================
# 簽署頁
# ============================
add_heading(doc, '報告簽署', level=1)
add_body(doc, '報告人：臺東縣警察局鑑識科長  林正倫')
add_body(doc, '       （照相）警務員______')
add_body(doc, '       （採證）警務員______')
add_body(doc, '       （紀錄）警務員______')
doc.add_paragraph()
add_body(doc, '報告日期：115年  月  日')
doc.add_paragraph()
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = p.add_run('現場勘察報告頁碼 1')
set_font(r, size=10, bold=True)
p2 = doc.add_paragraph()
p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
r2 = p2.add_run('臺東縣警察局鑑識科')
set_font(r2, size=10, bold=True)

# 儲存
doc.save(OUTPUT)
print(f'完成！已輸出至：\n{OUTPUT}')
