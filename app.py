import streamlit as st
import requests
from PIL import Image
import json
import base64
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
import io
import datetime

st.set_page_config(page_title="SiteSnap AI Pro - 香港機電工程 AI 文書系統", layout="centered")

try:
    API_KEY = st.secrets["GEMINI_API_KEY"]
    ACCESS_CODE = st.secrets.get("ACCESS_CODE", "HKU2026")
except Exception:
    API_KEY = ""
    ACCESS_CODE = "HKU2026"

st.sidebar.title("🔐 會員授權驗證")
user_code = st.sidebar.text_input("輸入公司/個人授權碼", type="password", placeholder="請聯絡管理員獲取試用碼")

if user_code != ACCESS_CODE:
    st.title("🏗️ SiteSnap AI Pro")
    st.subheader("專為香港機電工程 (MEP / Building Services) 打造的 AI 文書自動化平台")
    st.info("👈 請先於左邊欄輸入【授權碼】以解鎖系統功能。")
    st.markdown("""
    ### ✨ 核心功能一覽：
    * **📸 地盤執漏報告 (Defect List Excel)：** 手機影相＋廣東話語音，3秒生成中英對照標準 Excel 報告。
    * **📝 施工方案生成器 (Method Statement Word)：** 符合香港勞工處及 EMSD COP 安全標準之顧問級文件。
    * **⚙️ 測試及調試程序 (T&C Plan Word)：** 自動生成調試步驟及現場簽名驗收表。
    
    📩 *如需申請 7 天免費試用或公司團隊訂閱，請聯絡創辦人。*
    """)
    st.stop()

st.title("🏗️ SiteSnap AI Pro - 香港機電文書系統")
st.sidebar.success("✅ 授權已驗證")
st.sidebar.markdown("---")

st.sidebar.subheader("🏢 報告信頭設定 (Letterhead)")
company_name = st.sidebar.text_input("承建商公司名稱", value="POWER SMART ENGINEERING LTD.")
project_ref = st.sidebar.text_input("工程編號 (Project Ref)", value="J-2026-MEP-001")
prepared_by = st.sidebar.text_input("提交人 (Prepared By)", value="Project Coordinator")

st.sidebar.markdown("---")
mode = st.sidebar.radio(
    "📂 選擇文書模組：",
    [
        "1. 地盤執漏報告 (Defect List Excel)",
        "2. 施工方案生成器 (Method Statement Word)",
        "3. 測試及調試程序 (T&C Plan Word)"
    ]
)

def call_gemini(prompt, image_bytes=None):
    base = "https://" + "https://googleapis.com"
    url = base + "/v1beta/models/gemini-3.5-flash-lite:generateContent"
    headers = {
        "Content-Type": "application/json",
        "x-goog-api-key": API_KEY
    }
    parts = [{"text": prompt}]
    if image_bytes:
        b64_str = base64.b64encode(image_bytes).decode("utf-8")
        parts.append({
            "inline_data": {
                "mime_type": "image/jpeg",
                "data": b64_str
            }
        })
    payload = {"contents": [{"parts": parts}]}
    resp = requests.post(url, headers=headers, json=payload, timeout=60)
    if resp.status_code != 200:
        raise Exception(f"API 錯誤 ({resp.status_code}): {resp.text}")
    result = resp.json()
    return result["candidates"][0]["content"]["parts"][0]["text"]

# ==========================================
# 模組 1：地盤執漏報告 (Defect List Excel)
# ==========================================
if mode == "1. 地盤執漏報告 (Defect List Excel)":
    st.subheader("📸 地盤執漏報告生成器 (Excel)")
    if "defects" not in st.session_state:
        st.session_state.defects = []

    uploaded_file = st.file_uploader("1. 上傳地盤執漏相片", type=["jpg", "jpeg", "png"])
    voice_note = st.text_area("2. 輸入廣東話/Chinglish 備註（例如：12樓電錶房 DB箱門鉸鬆，叫阿明下星期三搞掂）")

    if st.button("✨ AI 生成執漏紀錄"):
        if not uploaded_file or not voice_note:
            st.warning("請上傳相片同輸入備註！")
        else:
            with st.spinner("Gemini 工程師正在睇相兼整理報告..."):
                try:
                    img_bytes = uploaded_file.getvalue()
                    prompt = f"""
                    你是一位香港資深機電工程師（Building Services Engineer）。請根據這張地盤相片及現場口語備註：「{voice_note}」，
                    整理成標準的香港商業裝修/機電工程執漏（Defect List）紀錄。
                    請嚴格以 JSON 格式輸出以下欄位（不要加 markdown 符號）：
                    {{
                        "location": "具體位置（中英對照，例如 12/F Switch Room 12樓電錶房）",
                        "trade": "負責工種（例如 Electrical 電力 / MVAC 冷氣 / Fire Services 消防 / Builder Work 泥水）",
                        "description_en": "專業英文工程描述（簡潔準確）",
                        "description_zh": "專業繁體中文書面語描述",
                        "action_by": "負責判頭或人士（如無提及填 TBC）",
                        "target_date": "預計完成日期（根據備註推算，今日是 {datetime.date.today()}，如無提及填 ASAP）"
                    }}
                    """
                    raw_text = call_gemini(prompt, img_bytes)
                    raw_text = raw_text.strip().replace("```json", "").replace("```", "")
                    data = json.loads(raw_text)
                    data["image_bytes"] = img_bytes
                    st.session_state.defects.append(data)
                    st.success("✅ 已成功加入執漏清單！")
                except Exception as e:
                    st.error(f"生成失敗：{e}")

    if st.session_state.defects:
        st.markdown("---")
        for idx, item in enumerate(st.session_state.defects):
            with st.expander(f"#{idx+1} | {item['location']} - {item['trade']}", expanded=True):
                col1, col2 = st.columns([1, 2])
                col1.image(item["image_bytes"], use_container_width=True)
                col2.write(f"**英文：** {item['description_en']}")
                col2.write(f"**中文：** {item['description_zh']}")
                col2.write(f"**負責方：** {item['action_by']} | **限期：** {item['target_date']}")
                if col2.button(f"🗑️ 刪除此項 (#{idx+1})", key=f"del_{idx}"):
                    st.session_state.defects.pop(idx)
                    st.rerun()

        wb = Workbook()
        ws = wb.active
        ws.title = "Defect List"

        ws.merge_cells('A1:H1')
        ws['A1'] = f"{company_name} - SITE DEFECT & RECTIFICATION LIST (Project Ref: {project_ref})"
        ws['A1'].font = Font(name="Arial", size=13, bold=True, color="1F4E78")
        ws['A1'].alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[1].height = 25

        ws.merge_cells('A2:H2')
        ws['A2'] = f"Prepared By: {prepared_by}   |   Date: {datetime.date.today()}"
        ws['A2'].font = Font(name="Arial", size=10, italic=True)
        ws.row_dimensions[2].height = 20

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="Arial", size=11, bold=True, color="FFFFFF")
        cell_font = Font(name="Arial", size=10)
        thin_border = Border(
            left=Side(style='thin', color='BFBFBF'),
            right=Side(style='thin', color='BFBFBF'),
            top=Side(style='thin', color='BFBFBF'),
            bottom=Side(style='thin', color='BFBFBF')
        )

        headers = ["Item", "Location 位置", "Trade 工種", "Description (EN)", "問題描述 (中)", "Photo 相片", "Action By 判頭", "Target Date 限期"]
        ws.append(headers)
        ws.row_dimensions[3].height = 28
        for col_idx in range(1, 9):
            c = ws.cell(row=3, column=col_idx)
            c.fill, c.font, c.border = header_fill, header_font, thin_border
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        col_widths = {'A': 8, 'B': 22, 'C': 18, 'D': 36, 'E': 32, 'F': 24, 'G': 16, 'H': 15}
        for col_letter, width in col_widths.items():
            ws.column_dimensions[col_letter].width = width

        for idx, item in enumerate(st.session_state.defects, 1):
            row_num = idx + 3
            ws.row_dimensions[row_num].height = 115
            ws.append([idx, item['location'], item['trade'], item['description_en'], item['description_zh'], "", item['action_by'], item['target_date']])
            for col_idx in range(1, 9):
                c = ws.cell(row=row_num, column=col_idx)
                c.font, c.border = cell_font, thin_border
                c.alignment = Alignment(
                    horizontal="center" if col_idx in [1, 7, 8] else "left",
                    vertical="center",
                    wrap_text=True
                )
            pil_img = Image.open(io.BytesIO(item["image_bytes"]))
            pil_img.thumbnail((135, 135))
            thumb_io = io.BytesIO()
            pil_img.save(thumb_io, format="PNG")
            thumb_io.seek(0)
            ws.add_image(XLImage(thumb_io), f"F{row_num}")

        excel_buffer = io.BytesIO()
        wb.save(excel_buffer)
        excel_buffer.seek(0)
        st.download_button(
            "📥 一鍵下載標準 Excel 執漏報告（含公司信頭）",
            data=excel_buffer,
            file_name=f"{project_ref}_Defect_Report_{datetime.date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

# ==========================================
# 模組 2：施工方案生成器 (Method Statement Word)
# ==========================================
elif mode == "2. 施工方案生成器 (Method Statement Word)":
    st.subheader("📝 施工方案生成器 (Method Statement)")
    project_name = st.text_input("項目名稱 / 地點", placeholder="例如：One Taikoo Place 15/F Office Fitting-Out")
    work_scope = st.text_area("施工內容及設備細節", placeholder="例如：安裝 2 台 400A LV Switchboard 及相關 Armoured Cable 敷設，需於週末大廈停電時段進行吊運及接駁")
    lang_choice = st.selectbox("輸出語言格式", ["全英文 (香港顧問/大判標準格式)", "中英對照 (方便前線師傅及顧問審閱)"])

    if st.button("✨ AI 生成專業 Method Statement (Word)"):
        if not project_name or not work_scope:
            st.warning("請填寫項目名稱同施工內容！")
        else:
            with st.spinner("正在根據香港機電工程安全及顧問標準撰寫 Method Statement..."):
                try:
                    prompt = f"""
                    你是一位香港註冊屋宇裝備工程師（RPE - Building Services）。請為以下工程項目撰寫一份專業、可直接提交予顧問（Consultant）審批的 Method Statement（施工方案）。
                    承建商：{company_name}
                    項目地點：{project_name}
                    施工內容：{work_scope}
                    語言要求：{lang_choice}

                    請包含以下完整章節，並使用清晰純文字段落與項目符號（不要使用 Markdown 星號 ** 或 # 符號）：
                    1. PROJECT INFORMATION & PURPOSE (工程簡介與目的)
                    2. SCOPE OF WORKS (施工範圍)
                    3. MANPOWER & ORGANIZATION (人員架構與資格要求，如註冊電業工程人員 REW、安全督導員)
                    4. TOOLS, EQUIPMENT & PPE (所需工具、測試儀器及個人防護裝備)
                    5. STEP-BY-STEP WORK PROCEDURE (詳細施工步驟，包括隔離上鎖 LOTO、吊運、安裝及清理)
                    6. SAFETY & RISK ASSESSMENT SUMMARY (安全措施及主要風險評估，符合香港勞工處及機電署《電力(線路)規例工作守則》COP)
                    7. EMERGENCY & CONTINGENCY PLAN (緊急應變措施)
                    """
                    doc_text = call_gemini(prompt)

                    doc = Document()
                    comp_p = doc.add_paragraph()
                    comp_run = comp_p.add_run(company_name)
                    comp_run.bold = True
                    comp_run.font.size = Pt(14)
                    comp_run.font.color.rgb = RGBColor(31, 78, 120)

                    title = doc.add_heading('METHOD STATEMENT (施工方案)', 0)
                    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

                    p_meta = doc.add_paragraph()
                    p_meta.add_run(f"Project: {project_name}\n").bold = True
                    p_meta.add_run(f"Project Ref: {project_ref}   |   Prepared By: {prepared_by}   |   Date: {datetime.date.today()}\n")

                    for line in doc_text.split('\n'):
                        line = line.strip()
                        if not line:
                            continue
                        if line[0].isdigit() and '.' in line[:4]:
                            h = doc.add_heading(line, level=1)
                            for run in h.runs:
                                run.font.color.rgb = RGBColor(31, 78, 120)
                        else:
                            p = doc.add_paragraph(line)
                            p.style.font.size = Pt(10.5)

                    doc_buffer = io.BytesIO()
                    doc.save(doc_buffer)
                    doc_buffer.seek(0)

                    st.success("✅ Method Statement 已生成完畢！")
                    with st.expander("👀 預覽文件內容", expanded=True):
                        st.text(doc_text)
                    st.download_button(
                        label="📥 一鍵下載標準 Word 檔案 (.docx)",
                        data=doc_buffer,
                        file_name=f"{project_ref}_Method_Statement_{datetime.date.today()}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                except Exception as e:
                    st.error(f"生成失敗：{e}")

# ==========================================
# 模組 3：測試及調試程序 (T&C Plan Word)
# ==========================================
elif mode == "3. 測試及調試程序 (T&C Plan Word)":
    st.subheader("⚙️ 測試及調試程序生成器 (T&C Procedure & Checklist)")
    tc_project = st.text_input("項目名稱 / 地點", placeholder="例如：太古坊商業辦公室裝修項目")
    tc_system = st.text_area("測試系統及參數", placeholder="例如：VAV Box 風量調節系統及 Split-type 冷氣機組 T&C，包括風量平衡（Air Balancing）、排水測試及 BMS 訊號對點")

    if st.button("✨ AI 生成 T&C 程序及現場簽名表格 (Word)"):
        if not tc_project or not tc_system:
            st.warning("請填寫項目及測試系統細節！")
        else:
            with st.spinner("正在根據香港屋宇署/機電署 T&C 標準生成文件..."):
                try:
                    prompt = f"""
                    你是一位香港資深機電測試及調試工程師（Commissioning Engineer）。請為以下系統撰寫符合香港建築署（ArchSD）及機電署（EMSD）標準的 Testing & Commissioning (T&C) Procedure。
                    承建商：{company_name}
                    項目：{tc_project}
                    系統細節：{tc_system}

                    請用專業英文（輔以關鍵中文工程術語）輸出以下內容（不要使用 Markdown 星號 ** 或 # 符號）：
                    1. OBJECTIVE & REFERENCE STANDARDS (測試目的及參考標準，如 EMSD COP / CIBSE / BSRIA)
                    2. PRE-COMMISSIONING CHECKS (調試前檢查清單)
                    3. CALIBRATED TESTING INSTRUMENTS REQUIRED (所需已校準測試儀器清單)
                    4. STEP-BY-STEP T&C PROCEDURE (詳細測試及調試步驟與合格標準 Acceptance Criteria)
                    5. SAFETY PRECAUTIONS DURING TESTING (測試期間安全注意事項)
                    """
                    tc_text = call_gemini(prompt)

                    doc = Document()
                    comp_p = doc.add_paragraph()
                    comp_run = comp_p.add_run(company_name)
                    comp_run.bold = True
                    comp_run.font.size = Pt(14)
                    comp_run.font.color.rgb = RGBColor(31, 78, 120)

                    title = doc.add_heading('TESTING & COMMISSIONING (T&C) PROCEDURE', 0)
                    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

                    p_meta = doc.add_paragraph()
                    p_meta.add_run(f"Project: {tc_project}\n").bold = True
                    p_meta.add_run(f"Project Ref: {project_ref}   |   System: {tc_system}\nPrepared By: {prepared_by}   |   Date: {datetime.date.today()}\n")

                    for line in tc_text.split('\n'):
                        line = line.strip()
                        if not line:
                            continue
                        if line[0].isdigit() and '.' in line[:4]:
                            h = doc.add_heading(line, level=1)
                            for run in h.runs:
                                run.font.color.rgb = RGBColor(31, 78, 120)
                        else:
                            doc.add_paragraph(line)

                    doc.add_heading('6. SITE T&C INSPECTION SIGN-OFF RECORD (現場測試簽署紀錄)', level=1)
                    table = doc.add_table(rows=5, cols=4)
                    table.style = 'Table Grid'
                    hdr_cells = table.rows[0].cells
                    hdr_cells[0].text = 'Test Item 測試項目'
                    hdr_cells[1].text = 'Acceptance Criteria 合格標準'
                    hdr_cells[2].text = 'Result (Pass/Fail)'
                    hdr_cells[3].text = 'Witnessed By 簽署'

                    doc_buffer = io.BytesIO()
                    doc.save(doc_buffer)
                    doc_buffer.seek(0)

                    st.success("✅ T&C 程序及簽名表格已生成完畢！")
                    with st.expander("👀 預覽 T&C 內容", expanded=True):
                        st.text(tc_text)
                    st.download_button(
                        label="📥 一鍵下載 T&C 報告 Word 檔案 (.docx)",
                        data=doc_buffer,
                        file_name=f"{project_ref}_TC_Procedure_{datetime.date.today()}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                except Exception as e:
                    st.error(f"生成失敗：{e}")
