import os
import datetime
import io
import streamlit as st
from groq import Groq
from pypdf import PdfReader
from openpyxl import load_workbook

API_KEY = st.secrets.get("GROQ_API_KEY") or os.getenv("GROQ_API_KEY", "")
MODEL = "openai/gpt-oss-120b"
client = Groq(api_key=API_KEY)

st.set_page_config(page_title="جارفس", page_icon="🤖")
st.markdown(
    "<style>.stApp{direction:rtl;text-align:right;}"
    "[data-testid='stChatMessage']{direction:rtl;}</style>",
    unsafe_allow_html=True,
)

# ---------- تسجيل الدخول: مدير أو عميل ----------
ADMIN_PASSWORD = st.secrets.get("APP_PASSWORD", "")
CLIENTS = st.secrets.get("clients", {})


def find_client(pw):
    for key in CLIENTS:
        c = CLIENTS[key]
        if c.get("password") and c.get("password") == pw:
            return dict(c)
    return None


if "role" not in st.session_state:
    if not ADMIN_PASSWORD and not CLIENTS:
        st.session_state.role = "admin"
    else:
        st.title("🔒 جارفس")
        pw = st.text_input("كلمة السر", type="password")
        if pw:
            if ADMIN_PASSWORD and pw == ADMIN_PASSWORD:
                st.session_state.role = "admin"
                st.rerun()
            else:
                found = find_client(pw)
                if found:
                    st.session_state.role = "client"
                    st.session_state.client = found
                    st.rerun()
                else:
                    st.error("كلمة السر غير صحيحة")
        st.stop()

role = st.session_state.role
client_cfg = st.session_state.get("client", {})

IRAQ_RULES = (
    "النشاط في العراق. العملة الدينار العراقي (اكتب الأسعار مثل 25,000 دينار) "
    "ولا تستخدم الريال أو أي عملة أخرى إلا الدولار إذا ذُكر في المعلومات. "
    "الدفع والتواصل يتم غالباً عبر واتساب وتيليجرام وانستغرام. "
    "لا تخترع أي معلومة أو سعر غير موجود في معلومات النشاط."
)

DIALECTS = {
    "لهجة عراقية": "اكتب بلهجة عراقية بيضاء مفهومة ومحترمة (مثل: هلا بيك، شلونك، "
                   "اكو، ماكو، تدلل)، بدون مبالغة وبدون كلمات نابية.",
    "فصحى بسيطة": "اكتب بعربية فصحى بسيطة وودودة.",
}

SECTORS = {
    "متجر إلكتروني": {
        "style": "منتجات وعروض، بأسلوب حماسي يشجع على الشراء، "
                 "ويذكر التوصيل لكل المحافظات.",
        "info": """اسم المتجر: متجر الأناقة (بغداد)
المنتجات: عطور رجالية (من 25,000 إلى 80,000 دينار)، حقائب نسائية (من 35,000 إلى 120,000 دينار)
التوصيل: لكل المحافظات. بغداد 5,000 دينار (2 إلى 3 أيام)، باقي المحافظات 8,000 دينار (3 إلى 5 أيام)
توصيل مجاني للطلبات فوق 100,000 دينار
الدفع: عند الاستلام، زين كاش، كي كارد
الإرجاع: خلال 3 أيام بشرط عدم الاستخدام وبوجود الغلاف الأصلي
الطلب: عبر واتساب أو انستغرام
الدوام: يومياً 10 صباحاً إلى 10 مساءً""",
    },
    "عيادة / مركز تجميل": {
        "style": "خدمات علاجية وتجميلية، بأسلوب هادئ ومطمئن واحترافي، "
                 "دون وعود طبية مبالغ فيها.",
        "info": """اسم العيادة: مركز الإشراقة للتجميل (بغداد - المنصور)
الخدمات: تنظيف بشرة (35,000 دينار)، ليزر إزالة شعر (من 50,000 دينار للجلسة)، فيلر وبوتوكس (حسب تقييم الطبيب)
الاستشارة: 15,000 دينار وتُخصم عند إجراء العلاج
الدوام: السبت إلى الخميس، 11 صباحاً إلى 8 مساءً، والجمعة عطلة
الحجز: عبر واتساب أو الاتصال، ويؤكد الموظف الموعد
الإلغاء: قبل الموعد بـ 24 ساعة
الدفع: كاش بالدينار، كي كارد، زين كاش
ملاحظة: التشخيص والعلاج من اختصاص الطبيب فقط""",
    },
    "مطعم / كافيه": {
        "style": "أطباق ومشروبات وعروض، بأسلوب شهي وودود.",
        "info": """اسم المطعم: كافيه المساء (بغداد - الكرادة)
القائمة: برجر (8,000 دينار)، شاورما (4,000 دينار)، باستا (9,000 دينار)، قهوة مختصة (4,000 دينار)، حلويات (5,000 دينار)
الدوام: يومياً 12 ظهراً إلى 12 منتصف الليل
التوصيل: داخل الكرادة والمناطق القريبة، 3,000 دينار، 30 إلى 45 دقيقة
الدفع: كاش، كي كارد، زين كاش
الحجز: للمجموعات فوق 6 أشخاص قبلها بيوم
خيارات نباتية: متوفرة""",
    },
    "عقارات": {
        "style": "عقارات للبيع والإيجار، بأسلوب موثوق ومحترف مع إبراز الموقع والمساحة.",
        "info": """اسم المكتب: مكتب الأفق العقاري (بغداد)
الخدمات: بيع وشراء وإيجار دور وشقق وأراضي سكنية وتجارية
المناطق: بغداد وضواحيها
العملة: الأسعار غالباً بالدولار للبيع وبالدينار للإيجار، ويؤكدها الوسيط
العمولة: تُتفق مع الطرفين عند التعاقد
المعاينة: بموعد مسبق، يومياً عدا الجمعة
المستندات المطلوبة: هوية الأحوال المدنية وبطاقة السكن وسند الملكية (الطابو) للمالك
ملاحظة: التفاصيل القانونية والأسعار النهائية يؤكدها المكتب""",
    },
}

with st.sidebar:
    if role == "admin":
        st.header("⚙️ الإعدادات")
        sector = st.selectbox("المجال", list(SECTORS.keys()))
        dialect = st.selectbox("الأسلوب", list(DIALECTS.keys()))
        store_info = st.text_area(
            "معلومات النشاط", SECTORS[sector]["info"],
            height=300, key=f"info_{sector}",
        )
    else:
        sector = client_cfg.get("sector", "")
        if sector not in SECTORS:
            sector = list(SECTORS.keys())[0]
        dialect = client_cfg.get("dialect", "لهجة عراقية")
        if dialect not in DIALECTS:
            dialect = "لهجة عراقية"
        store_info = client_cfg.get("info", SECTORS[sector]["info"])
        st.header("👋 أهلاً بك")
        st.write(client_cfg.get("name", ""))
    mode = st.selectbox("الوكيل", ["تلقائي", "المحتوى", "خدمة العملاء", "التحليل"])
    uploaded = st.file_uploader("📎 ارفع ملف (PDF أو Excel أو نص)", type=["pdf", "xlsx", "txt"])
    if st.button("🗑️ محادثة جديدة"):
        st.session_state.messages = []
        st.rerun()
    if st.button("🚪 تسجيل الخروج"):
        st.session_state.clear()
        st.rerun()

COMMON = IRAQ_RULES + " " + DIALECTS[dialect]

AGENTS = {
    "content": "أنت وكيل كتابة محتوى تسويقي لنشاط في مجال: " + sector +
               ". الأسلوب المطلوب: " + SECTORS[sector]["style"] + " " + COMMON +
               " اكتب منشورات ورسائل وأوصافاً جذابة اعتماداً على معلومات النشاط:\n"
               + store_info,
    "support": "أنت وكيل خدمة عملاء مهذب لنشاط في مجال: " + sector + ". " + COMMON +
               " أجب فقط من المعلومات التالية، وإن لم تجد الجواب قل إنك ستحوّل "
               "السؤال لموظف:\n" + store_info,
    "analyst": "أنت وكيل تحليل وتلخيص. " + DIALECTS[dialect] +
               " لخّص النصوص والبيانات في نقاط واضحة مع أهم الاستنتاجات.",
}
NAMES = {"content": "المحتوى", "support": "خدمة العملاء", "analyst": "التحليل"}
MANUAL = {"المحتوى": "content", "خدمة العملاء": "support", "التحليل": "analyst"}

ROUTER = (
    "صنّف طلب المستخدم إلى واحد فقط: content (كتابة محتوى أو إعلان أو وصف)، "
    "support (سؤال عميل عن الخدمات أو الأسعار أو المواعيد أو التوصيل)، "
    "analyst (تلخيص أو تحليل). الطلب قد يكون بلهجة عراقية. "
    "أجب بكلمة واحدة فقط."
)


@st.cache_resource
def usage_counter():
    return {"day": "", "count": 0}


DAILY_LIMIT = 200
SESSION_LIMIT = 30


def read_file(f):
    name = f.name.lower()
    if name.endswith(".pdf"):
        reader = PdfReader(f)
        text = "\n".join((p.extract_text() or "") for p in reader.pages)
    elif name.endswith(".xlsx"):
        wb = load_workbook(io.BytesIO(f.read()), data_only=True)
        lines = []
        for ws in wb.worksheets:
            lines.append("ورقة: " + ws.title)
            for row in ws.iter_rows(values_only=True):
                lines.append(" | ".join("" if c is None else str(c) for c in row))
        text = "\n".join(lines)
    else:
        text = f.read().decode("utf-8", errors="ignore")
    return text[:12000]


def route(text):
    r = client.chat.completions.create(
        model=MODEL,
        messages=[{"role": "system", "content": ROUTER},
                  {"role": "user", "content": text}],
    )
    out = r.choices[0].message.content.strip().lower()
    for name in AGENTS:
        if name in out:
            return name
    return "support"


st.title("🤖 جارفس")
st.caption(f"مساعدك الذكي لمجال: {sector}")

if "messages" not in st.session_state:
    st.session_state.messages = []

for m in st.session_state.messages:
    with st.chat_message(m["role"]):
        if m.get("agent"):
            st.caption(f"الوكيل: {NAMES[m['agent']]}")
        st.write(m["content"])

text = st.chat_input("اكتب طلبك هنا...")
if text:
    usage = usage_counter()
    today = str(datetime.date.today())
    if usage["day"] != today:
        usage["day"] = today
        usage["count"] = 0
    st.session_state.setdefault("n", 0)
    if usage["count"] >= DAILY_LIMIT or st.session_state.n >= SESSION_LIMIT:
        st.warning("وصلنا للحد المسموح للاستخدام حالياً. حاول مرة ثانية لاحقاً.")
        st.stop()
    usage["count"] += 1
    st.session_state.n += 1

    st.session_state.messages.append({"role": "user", "content": text})
    with st.chat_message("user"):
        st.write(text)
    try:
        file_text = ""
        if uploaded:
            file_text = read_file(uploaded)
            uploaded.seek(0)
        agent = "analyst" if uploaded else (route(text) if mode == "تلقائي" else MANUAL[mode])
        history = [{"role": m["role"], "content": m["content"]}
                   for m in st.session_state.messages[-10:]]
        if file_text:
            history[-1]["content"] = (
                text + "\n\n--- محتوى الملف ---\n" + file_text
            )
        r = client.chat.completions.create(
            model=MODEL,
            messages=[{"role": "system", "content": AGENTS[agent]}] + history,
        )
        answer = r.choices[0].message.content
    except Exception as e:
        agent, answer = "support", f"حدث خطأ: {e}"
    st.session_state.messages.append(
        {"role": "assistant", "content": answer, "agent": agent}
    )
    with st.chat_message("assistant"):
        st.caption(f"الوكيل: {NAMES[agent]}")
        st.write(answer)
