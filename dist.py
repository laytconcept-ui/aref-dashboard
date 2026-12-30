import streamlit as st
import pandas as pd
import plotly.express as px
import os
import time
import io
import hmac

# مكتبات توليد التقرير التنفيذي PDF
from reportlab.lib.pagesizes import A4
from reportlab.lib import colors
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle

# دعم اختياري للغة العربية داخل PDF في حالة توفر المكتبات
try:
    import arabic_reshaper
    from bidi.algorithm import get_display
    ARABIC_SUPPORT = True
except ImportError:
    ARABIC_SUPPORT = False


def fix_ar(text):
    """يعيد تشكيل النصوص العربية لملف PDF إن توفرت المكتبات."""
    s = str(text)
    if ARABIC_SUPPORT and any("\u0600" <= ch <= "\u06FF" for ch in s):
        return get_display(arabic_reshaper.reshape(s))
    return s


# ==========================================
# 1. إعدادات الصفحة
# ==========================================
st.set_page_config(
    page_title="بوابة إ-قسمي | مديرية الحوز",
    page_icon="🎓",
    layout="wide",
)

# ==========================================
# 2. تصميم CSS ومحاذاة الواجهة (RTL & Tajawal)
# ==========================================
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Tajawal:wght@400;500;700&display=swap');

    html, body, [class*="css"] {
        font-family: 'Tajawal', sans-serif;
        direction: rtl;
        text-align: right;
    }
    .stApp { background-color: #f4f7f9; }
    h1, h2, h3, h4, h5, h6,
    .stMarkdown h1, .stMarkdown h2, .stMarkdown h3,
    .stMarkdown h4, .stMarkdown h5, .stMarkdown h6 {
        text-align: right !important;
        direction: rtl !important;
    }
    div[data-testid="stMarkdownContainer"] {
        text-align: right !important;
        direction: rtl !important;
    }
    #MainMenu, footer, header, [data-testid="stToolbar"], .viewerBadge_container {
        visibility: hidden !important;
        display: none !important;
    }
    div[data-testid="metric-container"] {
        background-color: #f0f7ff;
        border: 1px solid #e0f2fe;
        padding: 20px;
        border-radius: 12px;
        box-shadow: 0 4px 10px rgba(0, 0, 0, 0.04);
        border-right: 5px solid #1d4ed8;
    }
    div[data-testid="stMetricValue"] {
        color: #1e293b;
        font-size: 2rem !important;
        font-weight: 700;
    }
    .system-title {
        color: #1d4ed8;
        text-align: center !important;
        font-size: 30px;
        font-weight: 700;
        margin-top: 10px;
    }
    .system-subtitle {
        color: #64748b;
        text-align: center !important;
        font-size: 16px;
        margin-bottom: 25px;
    }
    .presentation-box {
        background-color: #ffffff;
        padding: 20px;
        border-radius: 12px;
        margin-bottom: 25px;
        border: 1px solid #e2e8f0;
    }
    .login-card [data-testid="stForm"] {
        background-color: #ffffff;
        padding: 30px;
        border-radius: 15px;
        box-shadow: 0 4px 15px rgba(0, 0, 0, 0.05);
        border: 1px solid #e5e7eb;
    }
    </style>
""", unsafe_allow_html=True)

# ==========================================
# 3. الصلاحيات وتسجيل الدخول (Streamlit Secrets)
# ==========================================
if "logged_in" not in st.session_state:
    st.session_state.update({"logged_in": False, "username": "", "role": ""})


def load_users_db():
    """يقرأ حسابي الدخول من st.secrets."""
    try:
        auth = st.secrets["auth"]
        admin_user = str(auth["admin_user"]).strip()
        admin_pass = str(auth["admin_pass"])
        tuteur_user = str(auth["tuteur_user"]).strip()
        tuteur_pass = str(auth["tuteur_pass"])
    except Exception:
        return None

    if not admin_user or not admin_pass.strip() or not tuteur_user or not tuteur_pass.strip():
        return None

    return {
        admin_user.lower(): {"password": admin_pass, "role": "admin", "name": "جلال الكميلي"},
        tuteur_user.lower(): {"password": tuteur_pass, "role": "tuteur", "name": "مكون إقليمي"},
    }


users_db = load_users_db()

if users_db is None:
    st.error("⚠️ لم يتم العثور على بيانات الدخول في إعدادات التطبيق.")
    st.markdown(
        "المرجو إضافة كلمات المرور في **Streamlit Cloud ← Settings ← Secrets** "
        "بالشكل التالي، ثم الضغط على **Reboot** لإعادة تشغيل التطبيق:"
    )
    st.code(
        '[auth]\n'
        'admin_user = "jalal"\n'
        'admin_pass = "كلمة مرور قوية"\n'
        '\n'
        'tuteur_user = "tuteur1"\n'
        'tuteur_pass = "كلمة مرور قوية"',
        language="toml",
    )
    st.stop()

# ==========================================
# 4. إدارة البيانات (الاعتماد المباشر على Excel المحلي)
# ==========================================
FILE_PATH = "eQissmi_donnees_Haouz(1).xlsx"


def get_column_name(dataframe, target_name):
    """بحث مرن عن أسماء الأعمدة بغض النظر عن حالة الأحرف."""
    if dataframe.empty:
        return None
    for c in dataframe.columns:
        if target_name.lower() in str(c).lower():
            return c
    return None


def clean_dataframe(data_frame):
    """تنظيف أرقام التأجير وتوحيد قيم الحالة."""
    df_clean = data_frame.copy()
    df_clean.columns = df_clean.columns.astype(str).str.strip()

    ppr_col = get_column_name(df_clean, "PPR")
    if ppr_col:
        df_clean[ppr_col] = (
            df_clean[ppr_col]
            .astype(str)
            .str.strip()
            .str.replace(r"\.0$", "", regex=True)
        )

    status_col = get_column_name(df_clean, "Statut")
    if status_col:
        df_clean[status_col] = (
            df_clean[status_col]
            .fillna("Non")
            .astype(str)
            .str.strip()
            .str.capitalize()
        )
        # توحيد القيم الشاذة إلى Oui أو Non
        df_clean[status_col] = df_clean[status_col].apply(
            lambda x: "Oui" if x.lower() in ["oui", "yes", "validé", "valide", "نعم"] else "Non"
        )

    return df_clean


@st.cache_data(ttl=15)
def load_data():
    if os.path.exists(FILE_PATH):
        try:
            # تجريب القراءة من الصف الثاني أولاً (header=1)
            df_local = pd.read_excel(FILE_PATH, header=1)
            df_local.columns = df_local.columns.astype(str).str.strip()

            if "Bénéficiaire" in df_local.columns or "PPR" in df_local.columns:
                return clean_dataframe(df_local)

            # خيار احتياطي لتجريب الصف الأول (header=0)
            df_alt = pd.read_excel(FILE_PATH, header=0)
            return clean_dataframe(df_alt)
        except Exception as e:
            st.error(f"حدث خطأ أثناء قراءة ملف البيانات: {e}")

    return pd.DataFrame(
        columns=["Session", "Tuteur", "Bénéficiaire", "PPR", "Cycle", "Établissement", "Statut: Validé"]
    )


def to_excel_bytes(dataframe):
    """تحويل الجدول إلى ملف Excel جاهز للتحميل كنسخة احتياطية."""
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        dataframe.to_excel(writer, index=False, sheet_name="eQissmi_Haouz")
    return output.getvalue()


df = load_data()

# ضمان وجود الأعمدة الأساسية
default_columns = ["Session", "Tuteur", "Bénéficiaire", "PPR", "Cycle", "Établissement", "Statut: Validé"]
if not df.empty:
    for col in default_columns:
        if not get_column_name(df, col):
            df[col] = "Non" if "Statut" in col else "غير محدد"

# ==========================================
# 5. محرك تصدير التقرير التنفيذي PDF
# ==========================================
def generate_executive_pdf(data_frame, session_filter):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=30, leftMargin=30, topMargin=30, bottomMargin=30)
    story = []

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "DocTitle",
        parent=styles["Heading1"],
        fontName="Helvetica-Bold",
        fontSize=15,
        alignment=1,
        spaceAfter=15,
    )
    meta_style = ParagraphStyle(
        "Meta",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=10,
        alignment=1,
        spaceAfter=6,
        textColor=colors.gray,
    )

    story.append(Paragraph("ROYAUME DU MAROC - AREF MARRAKECH-SAFI", meta_style))
    story.append(Paragraph("DIRECTION PROVINCIALE AL HAOUZ", meta_style))
    story.append(Spacer(1, 8))
    story.append(Paragraph(f"RAPPORT EXECUTIF DU PROJET e-Qissmi ({fix_ar(session_filter)})", title_style))
    story.append(Spacer(1, 10))

    tot = len(data_frame)
    status_col = get_column_name(data_frame, "Statut")
    val = len(data_frame[data_frame[status_col].astype(str).str.lower() == "oui"]) if status_col and tot > 0 else 0
    non_val = tot - val
    taux_str = f"{(val / tot * 100):.1f}%" if tot > 0 else "0%"

    metrics_data = [
        ["Total Beneficiaires", "Valides (Succes)", "En Attente", "Taux de Reussite"],
        [str(tot), str(val), str(non_val), taux_str],
    ]
    t_metrics = Table(metrics_data, colWidths=[130, 130, 130, 130])
    t_metrics.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1d4ed8")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.whitesmoke),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, -1), 10),
        ("BOTTOMPADDING", (0, 0), (-1, 0), 8),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#f0f7ff")),
        ("GRID", (0, 0), (-1, -1), 1, colors.HexColor("#cbd5e1")),
    ]))
    story.append(t_metrics)
    story.append(Spacer(1, 25))

    story.append(Paragraph("Repartition par Tuteur:", styles["Heading2"]))
    tuteur_col = get_column_name(data_frame, "Tuteur")
    if tuteur_col and status_col:
        tuteur_summary = (
            data_frame.groupby(tuteur_col)
            .agg(
                Total=(status_col, "count"),
                Valides=(status_col, lambda x: (x.astype(str).str.lower() == "oui").sum()),
            )
            .reset_index()
        )

        tut_data = [["Tuteur", "Total Inscrits", "Valides", "Taux"]]
        for _, row in tuteur_summary.iterrows():
            t_taux = f"{(row['Valides'] / row['Total'] * 100):.1f}%" if row["Total"] > 0 else "0%"
            tut_data.append([fix_ar(row[tuteur_col]), str(row["Total"]), str(row["Valides"]), t_taux])

        t_tut = Table(tut_data, colWidths=[200, 100, 100, 120])
        t_tut.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1e293b")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ]))
        story.append(t_tut)

    doc.build(story)
    buffer.seek(0)
    return buffer


# ==========================================
# 6. القائمة الجانبية (Sidebar)
# ==========================================
with st.sidebar:
    st.markdown("<h3 style='text-align: center; color: #1d4ed8;'>مشروع إ-قسمي 2025/2026</h3>", unsafe_allow_html=True)
    st.markdown("---")

    if not st.session_state["logged_in"]:
        menu = st.radio("القائمة الرئيسية:", ["🏠 التقديم وطلب الانخراط", "🔐 ولوج الإدارة"])
    else:
        role_title = "رئيس مصلحة" if st.session_state["role"] == "admin" else "مكون إقليمي"
        st.markdown(
            f"<div style='text-align: center;'><strong>{st.session_state['username']}</strong><br>"
            f"<span style='color: #64748b; font-size: 0.9em;'>{role_title}</span></div>",
            unsafe_allow_html=True,
        )
        st.markdown("---")
        admin_menu = [
            "📊 لوحة القيادة التفاعلية",
            "✏️ تحرير وإدارة المعطيات",
            "📄 التقرير التركيبي التنفيذي",
            "🔍 فحص رقم التأجير (PPR)",
        ]
        if st.session_state["role"] != "admin":
            admin_menu = [m for m in admin_menu if not m.startswith("✏️")]
        menu = st.radio("خيارات الفضاء الإداري:", admin_menu)
        st.markdown("<br><br>", unsafe_allow_html=True)
        if st.button("تسجيل الخروج 🚪", use_container_width=True):
            st.session_state["logged_in"] = False
            st.rerun()

# ==========================================
# 7. محتوى الصفحات
# ==========================================

# --- 1. صفحة البداية للعموم ---
if menu == "🏠 التقديم وطلب الانخراط":
    c1, c2, c3 = st.columns([1, 2, 1])
    with c2:
        try:
            st.image("logo_2026.png", use_container_width=True)
        except Exception:
            pass

    st.markdown("<br>", unsafe_allow_html=True)
    st.markdown("### 📽️ العرض التقديمي لمشروع إ-قسمي")
    with st.container():
        st.markdown("<div class='presentation-box'>", unsafe_allow_html=True)
        st.video("https://www.youtube.com/watch?v=J_jKjB7Z8oA")
        st.info("💡 المرجو الاطلاع على العرض التقديمي للتعرف على محاور التكوين قبل تسجيل الطلب.")
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("---")
    st.markdown("### 📝 استمارة الانخراط في التكوين")
    with st.form("public_reg_form"):
        col1, col2 = st.columns(2)
        with col1:
            nom_prenom = st.text_input("الاسم والنسب الكامل:*")
            ppr = st.text_input("رقم التأجير (PPR):*")
            cycle = st.selectbox("السلك التعليمي:*", ["التعليم الابتدائي", "الثانوي الإعدادي", "الثانوي التأهيلي"])
        with col2:
            etab = st.text_input("المؤسسة التعليمية:*")
            session_name = st.selectbox("الدورة المرغوبة:", ["Session 2025/2026", "Session2 - FEV 2025"])
            tuteur_name = st.text_input("اسم المؤطر إن وجد:", value="")

        submitted = st.form_submit_button("تأكيد التسجيل 💾", type="primary", use_container_width=True)
        if submitted:
            if not nom_prenom.strip() or not ppr.strip() or not etab.strip():
                st.error("المرجو ملء الحقول الإجبارية.")
            else:
                clean_ppr = ppr.strip()
                ppr_col = get_column_name(df, "PPR")
                if not df.empty and ppr_col and clean_ppr in df[ppr_col].astype(str).values:
                    st.error(f"❌ رقم التأجير {clean_ppr} مسجل مسبقاً.")
                else:
                    new_row = {
                        "Session": session_name,
                        "Tuteur": tuteur_name.strip() if tuteur_name.strip() else "غير محدد",
                        "Bénéficiaire": nom_prenom.strip(),
                        "PPR": clean_ppr,
                        "Cycle": cycle,
                        "Établissement": etab.strip(),
                        "Statut: Validé": "Non",
                    }
                    df_updated = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
                    try:
                        df_updated.to_excel(FILE_PATH, index=False)
                        st.cache_data.clear()
                        st.success(f"✅ تم تسجيل الأستاذ(ة) {nom_prenom} بنجاح!")
                        st.balloons()
                    except Exception as e:
                        st.error(f"حدث خطأ أثناء الحفظ: {e}")

# --- 2. صفحة تسجيل الدخول للإدارة ---
elif menu == "🔐 ولوج الإدارة" and not st.session_state["logged_in"]:
    st.markdown("<br>", unsafe_allow_html=True)
    c1, c2, c3 = st.columns([1, 2, 1])
    with c2:
        try:
            st.image("logo_2026.png", use_container_width=True)
        except Exception:
            pass

    st.markdown("<div class='system-title'>نظام تتبع خطط العمل</div>", unsafe_allow_html=True)
    st.markdown("<div class='system-subtitle'>الأكاديمية الجهوية للتربية والتكوين - مراكش آسفي | مديرية الحوز</div>", unsafe_allow_html=True)

    _, form_col, _ = st.columns([1, 2, 1])
    with form_col:
        st.markdown("<div class='login-card'>", unsafe_allow_html=True)
        with st.form("login_form"):
            st.markdown("<h3 style='text-align: right; font-weight: bold;'>تسجيل الدخول</h3>", unsafe_allow_html=True)
            u_in = st.text_input("اسم المستخدم:")
            p_in = st.text_input("كلمة المرور:", type="password")
            if st.form_submit_button("تسجيل الدخول", use_container_width=True):
                u_key = (u_in or "").strip().lower()
                if u_key in users_db and hmac.compare_digest(users_db[u_key]["password"], p_in or ""):
                    st.session_state.update({
                        "logged_in": True,
                        "username": users_db[u_key]["name"],
                        "role": users_db[u_key]["role"],
                    })
                    st.rerun()
                else:
                    st.error("بيانات الدخول غير صحيحة.")
        st.markdown("</div>", unsafe_allow_html=True)

# --- 3. لوحة القيادة التفاعلية ---
elif menu == "📊 لوحة القيادة التفاعلية" and st.session_state["logged_in"]:
    top_col1, top_col2, top_col3 = st.columns([1, 2, 1])
    with top_col2:
        try:
            st.image("logo_2026.png", use_container_width=True)
        except Exception:
            pass

    st.markdown("### 📊 لوحة قيادة المؤشرات والتوزيع المؤسساتي")

    sess_col = get_column_name(df, "session")
    cycle_col = get_column_name(df, "cycle")
    status_col = get_column_name(df, "statut")
    etab_col = get_column_name(df, "Établissement") or get_column_name(df, "etab")

    f1, f2 = st.columns(2)
    with f1:
        s_opts = ["الكل"] + sorted(list(df[sess_col].dropna().unique().astype(str))) if sess_col else ["الكل"]
        sel_s = st.selectbox("📅 فلترة الدورة:", s_opts)
    with f2:
        c_opts = ["الكل"] + sorted(list(df[cycle_col].dropna().unique().astype(str))) if cycle_col else ["الكل"]
        sel_c = st.selectbox("🏫 فلترة السلك:", c_opts)

    df_v = df.copy()
    if sess_col and sel_s != "الكل":
        df_v = df_v[df_v[sess_col].astype(str) == sel_s]
    if cycle_col and sel_c != "الكل":
        df_v = df_v[df_v[cycle_col].astype(str) == sel_c]

    tot = len(df_v)
    val = len(df_v[df_v[status_col].astype(str).str.lower() == "oui"]) if status_col and tot > 0 else 0
    non_val = tot - val
    taux = round((val / tot * 100), 1) if tot > 0 else 0

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("إجمالي المستفيدين", f"{tot:,}")
    m2.metric("تمت المصادقة ✅", f"{val:,}")
    m3.metric("في الانتظار ⏳", f"{non_val:,}")
    m4.metric("نسبة الإنجاز 📈", f"{taux}%")
    st.markdown("<br>", unsafe_allow_html=True)

    if tot > 0:
        ch1, ch2 = st.columns(2)
        with ch1:
            st.markdown("#### 🔄 نسب المصادقة حسب السلك التعليمي")
            if cycle_col and status_col:
                cycle_summary = df_v.groupby([cycle_col, status_col]).size().reset_index(name="العدد")
                fig_cycle = px.bar(
                    cycle_summary,
                    x=cycle_col,
                    y="العدد",
                    color=status_col,
                    barmode="group",
                    color_discrete_map={"Oui": "#2ecc71", "Non": "#e74c3c"},
                )
                fig_cycle.update_layout(font=dict(family="Tajawal"), xaxis_title="", yaxis_title="")
                st.plotly_chart(fig_cycle, use_container_width=True)
        with ch2:
            st.markdown("#### 🏫 أعلى المؤسسات انخراطاً")
            if etab_col:
                top_etab = df_v[etab_col].value_counts().head(5).reset_index()
                top_etab.columns = ["المؤسسة", "العدد"]
                fig_etab = px.bar(
                    top_etab,
                    x="المؤسسة",
                    y="العدد",
                    text_auto=True,
                    color="العدد",
                    color_continuous_scale="Blues",
                )
                fig_etab.update_layout(font=dict(family="Tajawal"), xaxis_title="", yaxis_title="")
                st.plotly_chart(fig_etab, use_container_width=True)

# --- 4. تحرير البيانات التفاعلي ---
elif menu == "✏️ تحرير وإدارة المعطيات" and st.session_state["logged_in"]:
    if st.session_state["role"] != "admin":
        st.error("⛔ هذه الصفحة متاحة لرئيس المصلحة فقط.")
        st.stop()

    st.markdown("### ✏️ قاعدة البيانات التفاعلية")

    col_btn1, col_btn2 = st.columns([3, 1])
    with col_btn2:
        if not df.empty:
            st.download_button(
                label="📥 تحميل نسخة احتياطية (Excel)",
                data=to_excel_bytes(df),
                file_name="eQissmi_Haouz_Backup.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

    if not df.empty:
        edited_data = st.data_editor(
            df,
            num_rows="dynamic",
            use_container_width=True,
            height=450,
        )
        if st.button("💾 حفظ كافة التعديلات في الملف", type="primary"):
            try:
                edited_clean = clean_dataframe(edited_data)
                edited_clean.to_excel(FILE_PATH, index=False)
                st.cache_data.clear()
                st.success("✅ تم تحديث البيانات بنجاح.")
                time.sleep(1)
                st.rerun()
            except Exception as e:
                st.error(f"خطأ في الحفظ: {e}")
