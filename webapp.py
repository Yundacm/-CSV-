import io
import re
import random
from datetime import datetime
import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import get_column_letter

# ตั้งค่าหน้าเว็บ
st.set_page_config(page_title="ระบบจัดการไฟล์ 清单 อัตโนมัติ", page_icon="📦", layout="centered")
st.title("📦 ระบบจัดการไฟล์ 清单 อัตโนมัติ")

# แบ่งหน้าจอเป็น 3 แท็บตามประเภทงาน
tab1, tab2, tab3 = st.tabs([
    "📑 1. 清单优化",
    "💰 2. จัดการบิลขนส่งรายวัน (导出财务)",
    "📋 3. ตรวจสอบน้ำหนักและสรุปภาษี (生成B)"
])

# ==========================================
# TAB 1: 清单优化
# ==========================================
with tab1:
    st.subheader("อัปโหลดไฟล์清单 (สร้าง 3 ไฟล์พร้อมกัน)")
    uploaded_file_1 = st.file_uploader("ลากไฟล์ 清单 มาวางที่นี่", type=['csv'], key="uploader_tab1")

    if uploaded_file_1 is not None:
        try:
            raw_bytes_1 = uploaded_file_1.getvalue()
            df = None
            dtype_map = {'编码': str, '运单号': str, '收件人电话': str, '收件人身份证号码': str}
            
            for enc in ['utf-8-sig', 'utf-8', 'gb18030', 'gbk', 'cp874']:
                try:
                    df = pd.read_csv(io.BytesIO(raw_bytes_1), encoding=enc, dtype=dtype_map)
                    break
                except UnicodeDecodeError:
                    continue
            
            if df is None:
                df = pd.read_csv(
                    io.BytesIO(raw_bytes_1),
                    encoding='gb18030',
                    encoding_errors='replace',
                    dtype=dtype_map
                )

            def clean_text(val):
                if pd.isna(val):
                    return ""
                s = str(val)
                if s.endswith('.0'):
                    s = s[:-2]
                s = re.sub(r'[\x00-\x1f\x7f-\x9f]', '', s)
                return s.strip()

            # --- เตรียมข้อมูลสำหรับไฟล์ _证件 ---
            cert_cols = ['用户昵称', '运单号', '申报人名称', '收件人身份证号码']
            existing_cert_cols = [c for c in cert_cols if c in df.columns]
            df_cert = df[existing_cert_cols].copy()

            for col in existing_cert_cols:
                df_cert[col] = df_cert[col].apply(clean_text)

            if '运单号' in df_cert.columns:
                df_cert = df_cert.drop_duplicates(subset=['运单号'], keep='first')

            output3 = io.BytesIO()
            with pd.ExcelWriter(output3, engine='openpyxl') as writer:
                df_cert.to_excel(writer, index=False)
            output3.seek(0)

            # --- ทำความสะอาดคอลัมน์หลัก ---
            cols_to_clean = ['运单号', '编码', '收件人身份证号码', '收件人电话', '申报人名称', '用户昵称']
            for col in cols_to_clean:
                if col in df.columns:
                    df[col] = df[col].apply(clean_text)

            ignore_keywords = ['bento', 'kohkae', 'taokaenoi', 'bigsheet', 'taro', '燕窝', '大哥']

            def process_spec_row(row):
                spec = str(row.get('规格', ''))
                code = str(row.get('编码', '')) if not pd.isna(row.get('编码')) else ''
                prod = str(row.get('品名', '')).lower() if not pd.isna(row.get('品名')) else ''

                if not spec or pd.isna(row.get('规格')) or spec.strip() == '':
                    return pd.Series(["", "", "", False])

                spec = re.sub(r'(?i)f码', '均码', spec)
                spec = spec.lower()

                spec = re.sub(r'[\u4e00-\u9fa5]', lambda m: m.group() if m.group() in '粒片码均' else '', spec)
                if '粒' in spec and '片' in spec:
                    spec = spec.replace('片', '')

                spec = spec.replace(' ', '').replace('/', '')
                spec = re.sub(r'\*1(?!\d)', '', spec)

                if 'g' in spec or 'ml' in spec:
                    spec = spec.replace('粒', '').replace('片', '')
                if 'cm' in spec:
                    spec = spec.replace('片', '')

                if code.startswith('09') and '粒' in spec:
                    spec = spec.replace('粒', 'ml')

                if not code.startswith('09'):
                    def repl_decimal_g_ml(m):
                        v = float(m.group(1))
                        u = m.group(2)
                        return f"1{u}" if v < 1 else f"{int(v)}{u}"
                    spec = re.sub(r'(\d*\.\d+)\s*(g|ml)', repl_decimal_g_ml, spec)

                if '.' in spec and 'cm' in spec:
                    def repl_cm_num(m):
                        v_mm = float(m.group(0)) * 10
                        return str(int(v_mm)) if v_mm.is_integer() else str(round(v_mm, 4))

                    # แยกส่วนที่อยู่หลังเครื่องหมาย + ออกก่อน เพื่อไม่ให้ไปคูณของแถม/หน่วยอื่น
                    if '+' in spec:
                        main_part, rest_part = spec.split('+', 1)
                        rest_part = '+' + rest_part
                    else:
                        main_part, rest_part = spec, ''

                    parts = main_part.split('*')
                    last_cm_idx = max((i for i, p in enumerate(parts) if 'cm' in p), default=-1)
                    if last_cm_idx != -1:
                        for i in range(last_cm_idx + 1):
                            parts[i] = re.sub(r'\d+(?:\.\d+)?', repl_cm_num, parts[i]).replace('cm', 'mm')
                        spec = '*'.join(parts) + rest_part

                final_spec = spec
                highlight = False

                match = re.search(r'(\d+(?:\.\d+)?)\s*(g|ml|粒)\s*\*\s*(\d+)', final_spec)
                if match and (code == '01019900' or code.startswith('09')):
                    base_val = float(match.group(1))
                    unit = match.group(2)
                    multiplier = int(match.group(3))

                    do_multiply = True

                    if base_val > 100:
                        do_multiply = False
                        highlight = True
                    if code in ['09020240', '09010200']:
                        do_multiply = False
                    if '面膜' in prod or '眼膜' in prod:
                        do_multiply = False
                    if code == '01019900':
                        if unit == 'ml':
                            do_multiply = False
                        if any(kw in prod for kw in ignore_keywords):
                            do_multiply = False

                    if do_multiply:
                        new_val = round(base_val * multiplier, 4)
                        new_val_str = str(int(new_val)) if new_val.is_integer() else str(new_val)
                        final_spec = final_spec[:match.start()] + f"{new_val_str}{unit}" + final_spec[match.end():]

                base_new_spec = final_spec
                base_new_spec = re.sub(r'\+.*', '', base_new_spec)
                if 'cm' in base_new_spec or 'mm' in base_new_spec:
                    parts = base_new_spec.split('*')
                    last_unit_idx = -1
                    for i, p in enumerate(parts):
                        if p.endswith('cm') or p.endswith('mm'):
                            last_unit_idx = i
                    if last_unit_idx != -1:
                        base_new_spec = '*'.join(parts[:last_unit_idx + 1])
                else:
                    base_new_spec = re.sub(r'\*.*', '', base_new_spec)
                base_new_spec = base_new_spec.strip()

                spec_1 = base_new_spec
                spec_2 = (
                    base_new_spec
                    .replace('均码', 'Free size')
                    .replace('片', ' Pcs')
                    .replace('粒', ' Capsule')
                    .replace('码', ' Size')
                )

                return pd.Series([final_spec, spec_1, spec_2, highlight])

            if '规格' in df.columns:
                spec_results = df.apply(process_spec_row, axis=1)
                df['规格'] = spec_results[0]
                df['_spec_1'] = spec_results[1]
                df['_spec_2'] = spec_results[2]
                df['_highlight_spec'] = spec_results[3]
            else:
                df['_highlight_spec'] = False

            def get_city(address):
                if pd.isna(address) or str(address).strip() == "":
                    return ""
                addr_str = str(address).replace("中国", "")
                match = re.search(r'(?:省|自治区|^)([^省区]+?)市', addr_str)
                if match:
                    return match.group(1).strip()
                for city in ["北京", "上海", "天津", "重庆"]:
                    if city in addr_str:
                        return city
                return addr_str[:2]

            if '收件人城市' in df.columns and '收件人地址' in df.columns:
                empty_city_mask = df['收件人城市'].isna() | (df['收件人城市'].str.strip() == '')
                if empty_city_mask.any():
                    df.loc[empty_city_mask, '收件人城市'] = df.loc[empty_city_mask, '收件人地址'].apply(get_city)

            if '运单号' in df.columns:
                df = df.sort_values(by='运单号')
                waybill_counts = df['运单号'].value_counts()
                over_limit_waybills = waybill_counts[(waybill_counts > 20) & (waybill_counts.index != '')]
                df['_highlight_waybill'] = df['运单号'].isin(over_limit_waybills.index)
            else:
                over_limit_waybills = pd.Series(dtype=int)
                df['_highlight_waybill'] = False

            highlight_spec_mask = df['_highlight_spec'].values
            highlight_waybill_mask = df['_highlight_waybill'].values
            base_name = uploaded_file_1.name.rsplit('.', 1)[0]

            helper_cols = [c for c in ['_spec_1', '_spec_2', '_highlight_spec', '_highlight_waybill'] if c in df.columns]

            def apply_row_styles(target_df):
                styler = target_df.style
                if '规格' in target_df.columns:
                    styler = styler.apply(
                        lambda col: ['background-color: #FFFF00' if m else '' for m in highlight_spec_mask],
                        subset=['规格']
                    )
                if '运单号' in target_df.columns:
                    styler = styler.apply(
                        lambda col: ['background-color: #FF9999' if m else '' for m in highlight_waybill_mask],
                        subset=['运单号']
                    )
                return styler

            # ไฟล์ที่ 1: _Processed
            df1_save = df.drop(columns=helper_cols)
            st.session_state['processed_df'] = df1_save.copy()
            st.session_state['processed_filename'] = f"{base_name}_Processed.xlsx"
            output1 = io.BytesIO()
            with pd.ExcelWriter(output1, engine='openpyxl') as writer:
                apply_row_styles(df1_save).to_excel(writer, index=False)
            output1.seek(0)

            # ไฟล์ที่ 2: _规格
            df2_save = df.drop(columns=helper_cols)
            if '规格' in df.columns:
                idx = df2_save.columns.get_loc('规格')
                df2_save.insert(idx, '规格_1', df['_spec_1'].values)
                df2_save.insert(idx + 1, '规格_2', df['_spec_2'].values)

            output2 = io.BytesIO()
            with pd.ExcelWriter(output2, engine='openpyxl') as writer:
                apply_row_styles(df2_save).to_excel(writer, index=False)
            output2.seek(0)

            st.success("✅ ประมวลผลสำเร็จ! กดปุ่มด้านล่างเพื่อดาวน์โหลดไฟล์")

            if not over_limit_waybills.empty:
                st.error(f"🚨 พบเลข 运单号 ที่มีรายการเกิน 20 แถว จำนวน **{len(over_limit_waybills)}** เลข (ไฮไลต์สีแดงในไฟล์ Excel):")
                warn_lines = [f"- 运单号: `{wb}` (ซ้ำทั้งหมด **{cnt}** แถว)" for wb, cnt in over_limit_waybills.items()]
                st.markdown("\n".join(warn_lines))

            col1, col2, col3 = st.columns(3)
            with col1:
                st.download_button("📥 ดาวน์โหลด _Processed", output1, f"{base_name}_Processed.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            with col2:
                st.download_button("📥 ดาวน์โหลด _规格", output2, f"{base_name}_规格.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
            with col3:
                st.download_button("📥 ดาวน์โหลด _证件", output3, f"{base_name}_证件.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

        except Exception as e:
            st.error(f"เกิดข้อผิดพลาด: {e}")


# ==========================================
# TAB 2: ระบบจัดการบิลขนส่งรายวัน (process_daily_bill.py)
# ==========================================
with tab2:
    st.subheader("อัปโหลดไฟล์บิลรายวัน (สร้างไฟล์ 导出财务YYMMDD.xlsx)")
    uploaded_file_2 = st.file_uploader("ลากไฟล์ CSV บิลรายวันมาวางที่นี่", type=['csv'], key="uploader_tab2")

    VALID_PROVINCES = {
        '北京', '天津', '上海', '重庆',
        '河北省', '山西省', '辽宁省', '吉林省', '黑龙江省',
        '江苏省', '浙江省', '安徽省', '福建省', '江西省', '山东省',
        '河南省', '湖北省', '湖南省', '广东省', '海南省',
        '四川省', '贵州省', '云南省', '陕西省', '甘肃省', '青海省', '台湾省',
        '内蒙古自治区', '广西壮族自治区', '西藏自治区', '宁夏回族自治区', '新疆维吾尔自治区',
        '香港特别行政区', '澳门特别行政区'
    }

    def read_uploaded_csv_auto(file_obj) -> pd.DataFrame:
        raw_bytes = file_obj.getvalue()
        for enc in ['gb18030', 'gbk', 'utf-8-sig', 'utf-8']:
            try:
                df_temp = pd.read_csv(io.BytesIO(raw_bytes), encoding=enc, dtype=str)
                df_temp.columns = df_temp.columns.str.strip()
                return df_temp
            except UnicodeDecodeError:
                continue
        raise ValueError("ไม่สามารถอ่านไฟล์ CSV ได้ (รูปแบบ Encoding ไม่รองรับ)")

    def clean_control_chars(series: pd.Series) -> pd.Series:
        return series.fillna('').astype(str).apply(lambda x: re.sub(r'[\x00-\x1f\x7f]', '', x))

    def pinyin_sort_key(series: pd.Series) -> pd.Series:
        return series.fillna('').astype(str).apply(
            lambda x: x.lower().encode('gb18030', errors='replace')
        )

    def calc_display_width(text: str) -> int:
        return sum(2 if ord(ch) > 127 else 1 for ch in str(text))

    if uploaded_file_2 is not None:
        try:
            df_bill = read_uploaded_csv_auto(uploaded_file_2)

            target_cols = ['用户昵称', '运单号', '收件人名称', '省', '毛重', '长度', '宽度', '高度', '税金']
            missing_cols = [c for c in target_cols if c not in df_bill.columns]
            if missing_cols:
                st.error(f"❌ ไม่พบคอลัมน์ที่จำเป็นในไฟล์: {', '.join(missing_cols)}")
                st.stop()

            df_bill = df_bill[target_cols].copy()

            for col in target_cols:
                df_bill[col] = clean_control_chars(df_bill[col]).str.strip()

            int_cols = ['毛重', '长度', '宽度', '高度']
            for col in int_cols:
                df_bill[col] = pd.to_numeric(df_bill[col], errors='coerce').fillna(0).astype(int)

            df_bill['税金'] = pd.to_numeric(df_bill['税金'], errors='coerce').fillna(0.0)

            df_bill = df_bill.drop_duplicates(subset=['运单号'], keep='first').copy()

            df_bill['省'] = (
                df_bill['省']
                .str.replace(' ', '', regex=False)
                .str.replace('\u3000', '', regex=False)
                .str.replace('市', '', regex=False)
            )

            invalid_rows = df_bill[~df_bill['省'].isin(VALID_PROVINCES)]
            warnings = [
                f"- 运单号: `{row['运单号']}` | ค่าในคอลัมน์ 省: `'{row['省']}'`"
                for _, row in invalid_rows.iterrows()
            ]

            df_bill['毛重'] = df_bill['毛重'] / 1000.0
            df_bill['长度'] = df_bill['长度'] / 10.0
            df_bill['宽度'] = df_bill['宽度'] / 10.0
            df_bill['高度'] = df_bill['高度'] / 10.0

            df_bill = df_bill.sort_values(
                by='用户昵称',
                ascending=True,
                kind='mergesort',
                key=pinyin_sort_key
            ).reset_index(drop=True)

            yymmdd = datetime.now().strftime('%y%m%d')
            bill_filename = f"导出财务{yymmdd}.xlsx"

            output_bill = io.BytesIO()
            with pd.ExcelWriter(output_bill, engine='openpyxl') as writer:
                df_bill.to_excel(writer, index=False, sheet_name='Sheet1')
                ws = writer.sheets['Sheet1']

                for row_idx in range(2, len(df_bill) + 2):
                    cell = ws.cell(row=row_idx, column=2)
                    cell.number_format = '@'

                for col_idx, col_name in enumerate(df_bill.columns, start=1):
                    col_letter = get_column_letter(col_idx)
                    max_data_width = df_bill[col_name].map(calc_display_width).max() if not df_bill.empty else 0
                    max_len = max(max_data_width, calc_display_width(col_name))
                    ws.column_dimensions[col_letter].width = max_len + 4

            output_bill.seek(0)

            st.success(f"✅ จัดระเบียบข้อมูลสำเร็จ! จำนวนรายการสุทธิ: **{len(df_bill)}** แถว")

            if warnings:
                st.warning(f"⚠️ พบชื่อมณฑล (省) ที่ไม่ตรงกับรายชื่อมาตรฐาน **{len(warnings)}** รายการ:")
                with st.expander("คลิกเพื่อดูรายการที่ต้องตรวจสอบ", expanded=True):
                    st.markdown("\n".join(warnings))
            else:
                st.info("✅ ตรวจสอบชื่อมณฑล (省) ถูกต้องครบทุกรายการ")

            st.download_button(
                label=f"📥 ดาวน์โหลดไฟล์ {bill_filename}",
                data=output_bill,
                file_name=bill_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดในการประมวลผลบิล: {e}")


# ==========================================
# TAB 3: ตรวจสอบน้ำหนักและสรุปภาษี (生成B)
# ==========================================
with tab3:
    st.subheader("อัปโหลดไฟล์ 生成B (.xlsx)")
    if 'processed_df' in st.session_state:
        st.caption(f"🧠 พร้อมดึงข้อมูล 规格 และ 编码 จากหน่วยความจำ: `{st.session_state.get('processed_filename', 'Tab 1')}`")
    else:
        st.caption("ℹ️ หากต้องการคัดลอก 规格 → 规格型号 และ 编码 → 税号 อัตโนมัติ กรุณาประมวลผลไฟล์ในแท็บ 1 (清单优化) ก่อน")
    uploaded_file_3 = st.file_uploader("ลากไฟล์ 生成B (.xlsx) มาวางที่นี่", type=['xlsx'], key="uploader_tab3")

    if uploaded_file_3 is not None:
        try:
            wb = openpyxl.load_workbook(io.BytesIO(uploaded_file_3.getvalue()))
            ws1 = wb.worksheets[0]

            # 1. หาแถวสุดท้ายของข้อมูลจริง (ไม่นับแถว 合计 ด้านล่าง)
            last_row = ws1.max_row
            while last_row >= 5:
                val_a = str(ws1.cell(last_row, 1).value or "").strip()
                val_c = str(ws1.cell(last_row, 3).value or "").strip()
                if val_a == "合计":
                    last_row -= 1
                    break
                if val_c != "":
                    break
                last_row -= 1

            if last_row < 5:
                st.error("❌ ไม่พบข้อมูลในตาราง (ตั้งแต่แถวที่ 5 ลงไป)")
                st.stop()

            # 2. เก็บพิกัดและยกเลิกการผสานเซลล์ (Unmerge) ก่อน เพื่อไม่ให้ติด Error MergedCell read-only
            merged_ranges_coords = [
                (rng.min_row, rng.min_col, rng.max_row, rng.max_col)
                for rng in ws1.merged_cells.ranges
            ]
            for rng_str in [str(r) for r in ws1.merged_cells.ranges]:
                ws1.unmerge_cells(rng_str)

            # 3. ล้างสีพื้นหลังและคอมเมนต์เดิมในช่วงข้อมูล (C5 ถึง S)
            no_fill = PatternFill(fill_type=None)
            for r in range(5, last_row + 1):
                for c in range(3, 20):
                    cell = ws1.cell(r, c)
                    cell.fill = no_fill
                    if cell.comment is not None:
                        cell.comment = None

            # 4. แทรกคอลัมน์ J (Weight Check)
            ws1.insert_cols(10)  # แทรกที่คอลัมน์ J (index 10)
            ws1.cell(4, 10).value = "Weight Check"
            ws1.cell(4, 10).font = Font(bold=True)

            # ผสานเซลล์กลับคืนตามตำแหน่งใหม่ (คอลัมน์ >= 10 เลื่อนขวา 1 ช่อง, หัวตาราง A1:Z1 ขยายถึง AA1)
            for min_r, min_c, max_r, max_c in merged_ranges_coords:
                if min_r <= 3 and min_c == 1 and max_c >= 10:
                    new_min_c = min_c
                    new_max_c = max_c + 1
                else:
                    new_min_c = min_c + 1 if min_c >= 10 else min_c
                    new_max_c = max_c + 1 if max_c >= 10 else max_c
                ws1.merge_cells(
                    start_row=min_r, start_column=new_min_c,
                    end_row=max_r, end_column=new_max_c
                )

            # อัปเดตสูตรใน Sheet1 ที่เลื่อนคอลัมน์ (แถวข้อมูลและแถว 合计)
            def shift_formula_cols(formula_str):
                if not isinstance(formula_str, str) or not formula_str.startswith('='):
                    return formula_str
                def repl(m):
                    col_letters = m.group(1)
                    row_num = m.group(2)
                    col_idx = openpyxl.utils.column_index_from_string(col_letters)
                    if col_idx >= 10:
                        col_idx += 1
                    return f"{get_column_letter(col_idx)}{row_num}"
                return re.sub(r'\b([A-Z]{1,2})(\d+)\b', repl, formula_str)

            for r in range(5, ws1.max_row + 1):
                for c in range(1, ws1.max_column + 1):
                    val = ws1.cell(r, c).value
                    if isinstance(val, str) and val.startswith('='):
                        ws1.cell(r, c).value = shift_formula_cols(val)

            # 5. ตรวจสอบและปรับแก้ข้อมูลใน Sheet1
            blue_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
            red_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

            fixed_count = 0
            abnormal_items = []
            current_waybill = ""

            for r in range(5, last_row + 1):
                raw_wb = str(ws1.cell(r, 2).value or "").strip()
                if raw_wb != "":
                    current_waybill = raw_wb

                # เช็กคอลัมน์ H (毛重KG = col 8) และ I (净重KG = col 9)
                val_h = ws1.cell(r, 8).value
                val_i = ws1.cell(r, 9).value

                if val_i is not None and str(val_i).strip() != "":
                    try:
                        gross_w = float(val_h)
                        orig_net_w = float(val_i)
                        diff_w = orig_net_w - gross_w

                        if diff_w >= 0:
                            # สุ่มลดค่า 净重KG ให้น้อยกว่า 毛重KG ระหว่าง 0.01 - 0.10
                            rand_diff = random.randint(1, 10) / 100.0
                            new_net_w = round(gross_w - rand_diff, 2)
                            if new_net_w <= 0:
                                new_net_w = round(gross_w / 2.0, 2)

                            ws1.cell(r, 9).value = new_net_w
                            ws1.cell(r, 10).value = True
                            fixed_count += 1

                            if diff_w > 2.0:
                                ws1.cell(r, 9).fill = red_fill
                                abnormal_items.append(
                                    f"- แถว **{r}** | 运单编号: `{current_waybill}` "
                                    f"(毛重: `{gross_w}`, 净重เดิม: `{orig_net_w}` ➡️ ปรับเป็น: `{new_net_w}`)"
                                )
                            else:
                                ws1.cell(r, 9).fill = blue_fill
                        else:
                            ws1.cell(r, 10).value = True
                    except (ValueError, TypeError):
                        pass

                # 5.1 จัดการคอลัมน์ K (内件毛重KG = col 11): แบ่งกลุ่มตามเลขบิล (运单编号)
            # เปลี่ยนค่า 0 เป็น 0.01 พร้อมทำสีเหลือง และนำไปลบออกจากค่าที่มากที่สุดในเลขบิลเดียวกัน
            waybill_groups = {}
            curr_wb = ""
            for r in range(5, last_row + 1):
                raw_wb = str(ws1.cell(r, 2).value or "").strip()
                if raw_wb != "":
                    curr_wb = raw_wb
                if curr_wb not in waybill_groups:
                    waybill_groups[curr_wb] = []
                waybill_groups[curr_wb].append(r)

            k_adjusted_count = 0
            for wb_id, rows in waybill_groups.items():
                zero_rows = []
                valid_vals = []  # เก็บคู่ (row_index, float_value)

                for r in rows:
                    val_k = ws1.cell(r, 11).value
                    if val_k is not None and str(val_k).strip() != "":
                        try:
                            num_k = float(val_k)
                            if num_k == 0:
                                zero_rows.append(r)
                            else:
                                valid_vals.append((r, num_k))
                        except (ValueError, TypeError):
                            pass

                # หากมีรายการที่เป็น 0 ในเลขบิลนี้
                if zero_rows:
                    total_added = round(len(zero_rows) * 0.01, 4)

                    # เปลี่ยนช่องที่เป็น 0 ทั้งหมดเป็น 0.01 และไฮไลต์สีเหลือง
                    for zr in zero_rows:
                        ws1.cell(zr, 11).value = 0.01
                        ws1.cell(zr, 11).fill = yellow_fill
                        k_adjusted_count += 1

                    # นำผลรวมที่เพิ่มไปลบออกจากแถวที่มีค่า 内件毛重KG มากที่สุดในบิลเดียวกัน
                    if valid_vals:
                        max_row, max_val = max(valid_vals, key=lambda x: x[1])
                        new_max_val = round(max_val - total_added, 4)
                        ws1.cell(max_row, 11).value = new_max_val
                        # ไฮไลต์สีเหลืองที่ช่องที่ถูกหักออกด้วยเพื่อให้ตรวจสอบง่าย (หากไม่ต้องการสี ลบบรรทัดล่างนี้ได้)
                        ws1.cell(max_row, 11).fill = yellow_fill

            # 5.2 คัดลอก 规格 -> 规格型号 และ 编码 -> 税号 จากหน่วยความจำ Tab 1 (ถ้ามี)
            copied_count = 0
            if 'processed_df' in st.session_state:
                df_proc = st.session_state['processed_df']

                spec_col_idx = None
                tax_code_col_idx = None
                for c in range(1, ws1.max_column + 1):
                    hdr = str(ws1.cell(4, c).value or "").strip()
                    if hdr == "规格型号":
                        spec_col_idx = c
                    elif hdr == "税号":
                        tax_code_col_idx = c

                if spec_col_idx is None and tax_code_col_idx is None:
                    st.warning("⚠️ ไม่พบคอลัมน์ '规格型号' หรือ '税号' ในแถวที่ 4 ของไฟล์ 生成B")
                elif not all(col in df_proc.columns for col in ['运单号', '规格', '编码']):
                    st.warning("⚠️ ข้อมูลในหน่วยความจำไม่มีคอลัมน์ 运单号, 规格 หรือ 编码 ครบตามที่กำหนด")
                else:
                    proc_groups = {}
                    for _, prow in df_proc.iterrows():
                        wb_key = str(prow.get('运单号', '') or '').strip()
                        if wb_key.endswith('.0'):
                            wb_key = wb_key[:-2]
                        spec_val = "" if pd.isna(prow.get('规格')) else str(prow.get('规格')).strip()
                        code_val = "" if pd.isna(prow.get('编码')) else str(prow.get('编码')).strip()
                        if code_val.endswith('.0'):
                            code_val = code_val[:-2]
                        proc_groups.setdefault(wb_key, []).append((spec_val, code_val))

                    curr_wb = ""
                    wb_row_idx = {}
                    for r in range(5, last_row + 1):
                        raw_wb = str(ws1.cell(r, 2).value or "").strip()
                        if raw_wb != "":
                            curr_wb = raw_wb
                        idx_in_wb = wb_row_idx.get(curr_wb, 0)
                        wb_row_idx[curr_wb] = idx_in_wb + 1

                        items = proc_groups.get(curr_wb, [])
                        if idx_in_wb < len(items):
                            spec_val, code_val = items[idx_in_wb]
                            if spec_col_idx is not None:
                                ws1.cell(r, spec_col_idx).value = spec_val
                            if tax_code_col_idx is not None:
                                cell_tax = ws1.cell(r, tax_code_col_idx)
                                cell_tax.value = code_val
                                cell_tax.number_format = '@'  # คงเลข 0 นำหน้าของ 编码/税号
                            copied_count += 1
                            
            # 6. สร้างหรืออัปเดต Sheet2 สรุปยอดภาษีรายพัสดุอัตโนมัติ
            if "Sheet2" in wb.sheetnames:
                ws2 = wb["Sheet2"]
                ws2.delete_rows(1, ws2.max_row)
            else:
                ws2 = wb.create_sheet(title="Sheet2", index=1)

            ws2.cell(1, 1).value = "运单号"
            ws2.cell(1, 2).value = "运单编号"
            ws2.cell(1, 3).value = "应缴税款"
            ws2.cell(1, 4).value = "实缴税款"
            for c in range(1, 5):
                ws2.cell(1, c).font = Font(bold=True)

            current_waybill = ""
            sheet1_name = ws1.title

            for r in range(5, last_row + 1):
                s2_row = r - 3
                raw_wb = str(ws1.cell(r, 2).value or "").strip()

                if raw_wb != "":
                    current_waybill = raw_wb
                    ws2.cell(s2_row, 1).value = current_waybill
                    ws2.cell(s2_row, 2).value = current_waybill
                else:
                    ws2.cell(s2_row, 1).value = current_waybill

                ws2.cell(s2_row, 1).number_format = '@'
                ws2.cell(s2_row, 2).number_format = '@'
                ws2.cell(s2_row, 3).value = f"='{sheet1_name}'!Q{r}"
                ws2.cell(s2_row, 4).value = f'=IF(B{s2_row}<>"",SUMIF(A:A,B{s2_row},C:C),"")'

            ws2.column_dimensions['A'].width = 18
            ws2.column_dimensions['B'].width = 18
            ws2.column_dimensions['C'].width = 14
            ws2.column_dimensions['D'].width = 14
            # 6.1 แยกชื่อแบรนด์/ชื่อสินค้า และเปรียบเทียบระหว่าง 生成B กับ Processed ใน Sheet2 (เริ่มคอลัมน์ F)
            green_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")

            # ค้นหาคอลัมน์ 品名(注册品名) ในแถวที่ 4 ของ Sheet1
            genb_name_col_idx = None
            for c in range(1, ws1.max_column + 1):
                hdr = str(ws1.cell(4, c).value or "").strip()
                hdr_norm = hdr.replace('（', '(').replace('）', ')').replace(' ', '')
                if hdr_norm == "品名(注册品名)":
                    genb_name_col_idx = c
                    break

            # เตรียมข้อมูล 品名 จากหน่วยความจำ Tab 1 (Processed) จัดกลุ่มตามเลขบิล
            proc_name_groups = {}
            if 'processed_df' in st.session_state:
                df_proc_name = st.session_state['processed_df']
                if '运单号' in df_proc_name.columns and '品名' in df_proc_name.columns:
                    for _, prow in df_proc_name.iterrows():
                        wb_key = str(prow.get('运单号', '') or '').strip()
                        if wb_key.endswith('.0'):
                            wb_key = wb_key[:-2]
                        pname_val = "" if pd.isna(prow.get('品名')) else str(prow.get('品名')).strip()
                        proc_name_groups.setdefault(wb_key, []).append(pname_val)

            # ตารางจับคู่ชื่อแบรนด์ที่เขียนต่างกันระหว่าง 生成B กับ Processed
            BRAND_ALIASES = {
                '金城燕窝': 'siam',
                '东方': 'burapa',
                '虎星牌': 'tigerbalm',
                '花王乐而雅': 'laurier',
                '无品牌': 'nobrand',
                'fish': 'fisherman',
                '蓝象': 'blueelephant',
                '五马': 'wuma',
                '蛇牌': 'snakebrand',
                '瓦洛洛': 'warorot',
            }

            # คำย่อชื่อสินค้าที่ใช้บ่อย: ถ้า Processed มีคำเหล่านี้ แล้ว 生成B ตัดเหลือคำนั้น ถือว่าถูกต้องทันที
            SHORT_PRODUCT_KEYWORDS = [
                '鼻通', '精华液', '洗发水', '面霜', '染发膏', '染发剂', '海苔'
            ]

            def normalize_brand_for_compare(text):
                b = re.sub(r'\s+', '', str(text or "")).lower()
                return BRAND_ALIASES.get(b, b)

            def format_brand_title(text):
                # ทำให้แต่ละคำขึ้นต้นด้วยตัวพิมพ์ใหญ่ เฉพาะส่วนที่เป็นภาษาอังกฤษ
                s = re.sub(r'\s+', ' ', str(text or "")).strip()
                return re.sub(r'[A-Za-z]+', lambda m: m.group(0).capitalize(), s)

            def split_genb_name(raw_name):
                s = str(raw_name or "").strip()
                if not s:
                    return "", ""
                s_norm = re.sub(r'[（\(\-—–]', ' ', s)
                s_norm = re.sub(r'\s+', ' ', s_norm).strip()
                if ' ' in s_norm:
                    brand, prod = s_norm.split(' ', 1)
                else:
                    m = re.match(r'^([A-Za-z0-9&\.\']+)\s*([\u4e00-\u9fa5].*)$', s_norm)
                    if m:
                        brand, prod = m.group(1), m.group(2)
                    else:
                        brand, prod = s_norm, ""
                return format_brand_title(brand), prod.strip()

            def split_processed_name(raw_name):
                s = str(raw_name or "").strip()
                if not s:
                    return "", ""
                if '-' in s:
                    brand, prod = s.split('-', 1)
                else:
                    brand, prod = s, ""
                return format_brand_title(brand), prod.strip()

            def check_product_match(genb_prod, proc_prod, brand_cmp=""):
                # เงื่อนไขพิเศษรายแบรนด์
                if brand_cmp in ('taro', 'bento') and '泰式辣条' in str(genb_prod or ""):
                    return "MATCH"
                if brand_cmp == 'taokaenoi' and '海苔' in str(genb_prod or ""):
                    return "MATCH"

                g = re.sub(r'[\s\(\)（）\-\[\]【】]', '', str(genb_prod or "")).lower()
                p = re.sub(r'[\s\(\)（）\-\[\]【】]', '', str(proc_prod or "")).lower()
                if not g or not p:
                    return "EMPTY"

                # เงื่อนไขคำย่อสินค้ามาตรฐาน: ถ้ามีคำเดียวกันทั้งคู่ ถือว่า MATCH
                for kw in SHORT_PRODUCT_KEYWORDS:
                    if kw in g and kw in p:
                        return "MATCH"

                if g in p or p in g:
                    return "MATCH"
                g_chars = set(g)
                overlap = sum(1 for ch in g_chars if ch in p)
                ratio = overlap / len(g_chars) if g_chars else 0
                if ratio >= 0.5:
                    return "PARTIAL"
                return "CHECK"

            # เขียนหัวตารางเปรียบเทียบที่ Sheet2 (เริ่มคอลัมน์ F = 6 เพื่อไม่ทับคอลัมน์ A-D)
            comp_headers = [
                "品名(注册品名)",      # F (6)
                "Brand_生成B",         # G (7)
                "Product_生成B",       # H (8)
                "品名_Processed",      # I (9)
                "Brand_Processed",     # J (10)
                "Product_Processed",   # K (11)
                "Brand_Match",         # L (12)
                "Product_Check"        # M (13)
            ]
            for offset, h_text in enumerate(comp_headers):
                cell_h = ws2.cell(1, 6 + offset)
                cell_h.value = h_text
                cell_h.font = Font(bold=True)

            brand_mismatch_count = 0
            prod_check_count = 0
            curr_wb = ""
            wb_name_idx = {}

            for r in range(5, last_row + 1):
                s2_row = r - 3
                raw_wb = str(ws1.cell(r, 2).value or "").strip()
                if raw_wb != "":
                    curr_wb = raw_wb
                idx_in_wb = wb_name_idx.get(curr_wb, 0)
                wb_name_idx[curr_wb] = idx_in_wb + 1

                # ดึงค่าจาก 生成B
                genb_raw = str(ws1.cell(r, genb_name_col_idx).value or "").strip() if genb_name_col_idx else ""
                genb_brand, genb_prod = split_genb_name(genb_raw)

                # ดึงค่าจาก Processed (Tab 1)
                p_items = proc_name_groups.get(curr_wb, [])
                proc_raw = p_items[idx_in_wb] if idx_in_wb < len(p_items) else ""
                proc_brand, proc_prod = split_processed_name(proc_raw)

                # เทียบชื่อแบรนด์ (แปลงตาม BRAND_ALIASES ก่อนเทียบ)
                b1_cmp = normalize_brand_for_compare(genb_brand)
                b2_cmp = normalize_brand_for_compare(proc_brand)
                brand_match = (b1_cmp == b2_cmp) if (b1_cmp or b2_cmp) else True

                # เทียบชื่อสินค้า (ส่งชื่อแบรนด์ที่เทียบแล้วเข้าไปเช็กเงื่อนไข taro / bento)
                prod_status = check_product_match(genb_prod, proc_prod, b1_cmp or b2_cmp)

                ws2.cell(s2_row, 6).value = genb_raw
                ws2.cell(s2_row, 7).value = genb_brand
                ws2.cell(s2_row, 8).value = genb_prod
                ws2.cell(s2_row, 9).value = proc_raw
                ws2.cell(s2_row, 10).value = proc_brand
                ws2.cell(s2_row, 11).value = proc_prod
                ws2.cell(s2_row, 12).value = brand_match
                ws2.cell(s2_row, 13).value = prod_status

                # ไฮไลต์สีเมื่อแบรนด์ไม่ตรง
                if not brand_match:
                    ws2.cell(s2_row, 7).fill = red_fill
                    ws2.cell(s2_row, 10).fill = red_fill
                    ws2.cell(s2_row, 12).fill = red_fill
                    brand_mismatch_count += 1
                else:
                    ws2.cell(s2_row, 12).fill = green_fill

                # ไฮไลต์สีสถานะชื่อสินค้า
                if prod_status == "MATCH":
                    ws2.cell(s2_row, 13).fill = green_fill
                elif prod_status == "PARTIAL":
                    ws2.cell(s2_row, 13).fill = yellow_fill
                elif prod_status == "CHECK":
                    ws2.cell(s2_row, 13).fill = red_fill
                    prod_check_count += 1

            # ปรับความกว้างคอลัมน์ F-M ให้อ่านง่าย
            col_widths_comp = {
                'F': 26, 'G': 18, 'H': 20,
                'I': 28, 'J': 18, 'K': 24,
                'L': 13, 'M': 14
            }
            for col_l, w in col_widths_comp.items():
                ws2.column_dimensions[col_l].width = w

            # 7. ปรับความสูงของทุกแถวใน Sheet1 และ Sheet2 ให้เป็น 14 ทั้งหมด
            for r in range(1, ws1.max_row + 1):
                ws1.row_dimensions[r].height = 14

            for r in range(1, ws2.max_row + 1):
                ws2.row_dimensions[r].height = 14

            # บันทึกไฟล์ลง Memory
            output_gen_b = io.BytesIO()
            wb.save(output_gen_b)
            output_gen_b.seek(0)

            base_name_3 = uploaded_file_3.name.rsplit('.', 1)[0]
            out_filename_3 = f"{base_name_3}_Checked.xlsx"

            st.success(f"✅ ประมวลผลสำเร็จ! ปรับแก้คอลัมน์ 净重KG ทั้งหมด **{fixed_count}** แถว และปรับความสูงทุกแถวเป็น 14 เรียบร้อยแล้ว")
            if 'processed_df' in st.session_state:
                st.info(f"📋 คัดลอก 规格 → 规格型号 และ 编码 → 税号 จากหน่วยความจำ Tab 1 สำเร็จ **{copied_count}** แถว")
                
            if genb_name_col_idx is None:
                st.warning("⚠️ ไม่พบคอลัมน์ '品名(注册品名)' ในแถวที่ 4 ของไฟล์ 生成B (ข้ามการเทียบชื่อแบรนด์/สินค้า)")
            elif 'processed_df' in st.session_state:
                st.info(
                    f"🔍 เทียบชื่อใน Sheet2 เรียบร้อย: แบรนด์ไม่ตรง **{brand_mismatch_count}** แถว | "
                    f"ชื่อสินค้าควรตรวจสอบเพิ่ม (CHECK) **{prod_check_count}** แถว"
                )

            if abnormal_items:
                st.warning(f"⚠️ พบรายการที่ 净重KG เดิมมากกว่า 毛重KG เกิน 2.0 จำนวน **{len(abnormal_items)}** รายการ (ระบบปรับตัวเลขให้แล้วและไฮไลต์สีแดงในไฟล์):")
                with st.expander("คลิกเพื่อดูเลขพัสดุที่ผิดปกติ", expanded=True):
                    st.markdown("\n".join(abnormal_items))
            else:
                st.info("✅ ไม่พบรายการที่ 净重KG เกิน 毛重KG มากกว่า 2.0")

            st.download_button(
                label=f"📥 ดาวน์โหลดไฟล์ {out_filename_3}",
                data=output_gen_b,
                file_name=out_filename_3,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

        except Exception as e:
            st.error(f"เกิดข้อผิดพลาดในการประมวลผลไฟล์ 生成B: {e}")
