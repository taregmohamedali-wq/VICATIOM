import streamlit as st
import pandas as pd
from datetime import date, datetime, timedelta
from io import BytesIO
import os, json
import openpyxl

# --- التنسيق الجمالي ---
st.set_page_config(page_title="نظام الإجازات ", layout="wide")

st.markdown("""
    <style>
    .main { background-color: #0e1117; }
    .stMetric { background-color: #1a1c24; padding: 15px; border-radius: 10px; border-left: 5px solid #4CAF50; }
    .emp-card { background-color: #1e2130; padding: 20px; border-radius: 15px; border: 1px solid #30363d; margin-bottom: 20px; }
    </style>
    """, unsafe_allow_html=True)

# --- إدارة الإعدادات ---
DEFAULT_OUT_DIR = os.path.join(os.path.expanduser("~"), "Documents", "Vacation_Output")
CONFIG_FILE = os.path.join(DEFAULT_OUT_DIR, "vac_config.json")

def load_config():
    cfg = {"local_p": DEFAULT_OUT_DIR, "net_p": r"X:\HR\Vacations"}
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg.update(json.load(f))
        except: pass
    return cfg

cfg = load_config()

# --- القائمة الجانبية ---
with st.sidebar:
    st.header("🔍 البحث والمدخلات")
    search_id = st.text_input("🔢 رقم الموظف (EMP_ID):").strip()
    v_start = st.date_input("📅 بدء الإجازة:", value=date.today())
    v_days = st.number_input("⏳ مدة الإجازة:", min_value=1, value=30)
    
    st.write("---")
    with st.expander("⚙️ إعدادات المسارات"):
        lp = st.text_input("المسار المحلي:", value=cfg['local_p'])
        np = st.text_input("مسار الشبكة:", value=cfg['net_p'])
        if st.button("حفظ الإعدادات"):
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump({"local_p": lp, "net_p": np}, f)
            st.success("تم الحفظ")

# --- عرض البيانات الرئيسي ---
st.title(" نظام الإجازات ")

if search_id:
    try:
        # قراءة قاعدة البيانات وتنظيف أسماء الأعمدة من المسافات
        df = pd.read_excel("Database.xlsx")
        df.columns = df.columns.str.strip() 
        
        match = df[df['EMP_ID'].astype(str).str.strip() == search_id]
        
        if not match.empty:
            r = match.iloc[0]
            c_name = str(r.get('FULL_NAME', 'N/A'))
            
            # 1. جلب تاريخ الانضمام (DOJ)
            doj_raw = r.get('JOIN_DATE')
            doj = pd.to_datetime(doj_raw).date() if pd.notna(doj_raw) else None

            # 2. البحث عن عمود تاريخ العودة (بمرونة عالية)
            # سنبحث عن أي عمود يحتوي اسمه على "Last Back"
            col_name = [c for c in df.columns if "Last Back" in c]
            last_back_raw = r.get(col_name[0]) if col_name else None
            
            # --- المنطق الحاسم للخلية D10 ---
            h8_print_val = "FIRST" # الافتراضي
            calc_ref = doj         # المرجع الافتراضي للحساب

            if pd.notna(last_back_raw):
                raw_str = str(last_back_raw).strip().upper()
                if raw_str != "" and "VACATION" not in raw_str:
                    try:
                        # محاولة تحويله لتاريخ حقيقي
                        actual_date = pd.to_datetime(last_back_raw).date()
                        h8_print_val = str(actual_date) # يظهر التاريخ هنا
                        calc_ref = actual_date           # الحساب يبدأ من تاريخ العودة
                    except:
                        h8_print_val = "FIRST"
                else:
                    h8_print_val = "FIRST"
            
            # الحسابات
            work_days = (v_start - calc_ref).days if calc_ref else 0
            credit = round((work_days / 365) * 30, 2)
            v_end = v_start + timedelta(days=v_days)

            # --- عرض البطاقة الجمالية للتأكد قبل الطباعة ---
            st.markdown(f"""
            <div class="emp-card">
                <h3 style='margin-top:0; color:#4CAF50;'>👤 الموظف: {c_name}</h3>
                <p style='font-size:1.2em;'>📅 <b>اتاريخ العوده من الاجازة D10 هي:</b> <span style='color:#FFD700;'>{h8_print_val}</span></p>
                <p><b>اتاريخ مابشره  العمل:</b> {calc_ref}</p>
            </div>
            """, unsafe_allow_html=True)
            
            col1, col2, col3 = st.columns(3)
            col1.metric("أيام العمل (H10)", work_days)
            col2.metric("الرصيد المستحق (H11)", f"{credit} يوم")
            col3.metric("تاريخ العودة", str(v_end))

            st.write("---")

            if st.button("📥 تنفيذ وحفظ ملف الإكسيل"):
                wb = openpyxl.load_workbook("Vacation NEW Credit.xlsx")
                ws = wb.active
                
                # طباعة البيانات
                ws['C6'] = str(search_id)
                ws['C7'] = c_name
                ws['C8'] = str(r.get('POSITION', ''))
                ws['C9'] = str(doj)
                
                # --- هذا هو التعديل المطلوب ---
                ws['D10'] = h8_print_val  # سيطبع التاريخ إذا وجد أو كلمة FIRST
                ws['H8'] = h8_print_val   # سيطبع التاريخ إذا وجد أو كلمة FIRST
                
                ws['H9'] = v_start
                ws['H10'] = work_days
                ws['H11'] = credit
                
                ws['C12'] = v_start
                ws['D12'] = v_end
                ws['E12'] = v_days
                
                # الرواتب
                ws['C16'] = r.get('BASIC_SALARY', 0)
                ws['C17'] = r.get('HOUSING', 0)
                ws['C18'] = r.get('TRANSPORT', 0)
                ws['C19'] = r.get('Others', 0)
                ws['C20'] = r.get('Total', 0)
                
                ws['B25'] = str(r.get('PERSONAL_CODE', ''))
                ws['B28'] = str(search_id)
                ws['D28'] = c_name

                # الحفظ
                final_name = f"Vacation_{search_id}_{c_name}.xlsx"
                buffer = BytesIO()
                wb.save(buffer)
                
                for p in [lp, np]:
                    try:
                        os.makedirs(p, exist_ok=True)
                        with open(os.path.join(p, final_name), "wb") as f:
                            f.write(buffer.getvalue())
                    except: pass
                
                st.success(f"✅ تم الحفظ بنجاح: {final_name}")
                st.balloons()
        else:
            st.error("❌ رقم الموظف غير موجود")
    except Exception as e:
        st.error(f"⚠️ خطأ: {e}")