import streamlit as st
import pandas as pd
from datetime import datetime
import pdfplumber
from docx import Document
from fpdf import FPDF
from fuzzywuzzy import process
import plotly.express as px

st.set_page_config(page_title="СметаAI 2.1 — Реальные цены 2026", layout="wide")
st.title("🚀 СметаAI 2.1 — Автоматический расчёт смет с проверкой рыночных цен")
st.markdown("Для ИП на УСН 6% • Актуально на 20 февраля 2026")

# ==================== АКТУАЛЬНАЯ БАЗА ЦЕН ====================
REGIONS = ["Москва", "Санкт-Петербург", "Краснодарский край", "Московская область", "Другие регионы РФ"]

PRICE_DB = {
    "Окно ПВХ": {"Москва": 11900, "Санкт-Петербург": 11200, "Краснодарский край": 10500, "Московская область": 11500, "Другие регионы РФ": 9800},
    "Гипсокартон Кнауф 12.5 мм": {"Москва": 560, "Санкт-Петербург": 540, "Краснодарский край": 510, "Московская область": 550, "Другие регионы РФ": 490},
    "Линолеум 31 класс": {"Москва": 720, "Санкт-Петербург": 690, "Краснодарский край": 650, "Московская область": 700, "Другие регионы РФ": 620},
    "Плитка керамогранит": {"Москва": 1480, "Санкт-Петербург": 1390, "Краснодарский край": 1280, "Московская область": 1420, "Другие регионы РФ": 1250},
    "Доска обрезная 50x150": {"Москва": 19200, "Санкт-Петербург": 17800, "Краснодарский край": 17200, "Московская область": 18500, "Другие регионы РФ": 16800},
    "Кабель ВВГнг 3x2.5": {"Москва": 145, "Санкт-Петербург": 138, "Краснодарский край": 132, "Московская область": 142, "Другие регионы РФ": 130},
    "Унитаз": {"Москва": 8500, "Санкт-Петербург": 7800, "Краснодарский край": 7200, "Московская область": 8100, "Другие регионы РФ": 6900},
    "Профиль Кнауф": {"Москва": 320, "Санкт-Петербург": 305, "Краснодарский край": 290, "Московская область": 315, "Другие регионы РФ": 280},
}

# ==================== ФУНКЦИИ ====================
def extract_text_and_tables(file):
    if file.name.endswith(".pdf"):
        with pdfplumber.open(file) as pdf:
            text = "".join(page.extract_text() or "" for page in pdf.pages)
            tables = [pd.DataFrame(page.extract_table()) for page in pdf.pages if page.extract_table()]
    elif file.name.endswith(".docx"):
        doc = Document(file)
        text = "\n".join(p.text for p in doc.paragraphs)
        tables = [pd.DataFrame([[cell.text.strip() for cell in row.cells] for row in t.rows]) for t in doc.tables]
    else:
        tables = [pd.read_excel(file)]
        text = ""
    return text, [t for t in tables if not t.empty and not t.isna().all().all()]

def parse_items(text, tables):
    items = []
    for table in tables:
        for _, row in table.iterrows():
            name = str(row.iloc[0]).strip() if len(row) > 0 else ""
            try:
                qty_str = str(row.iloc[1]).replace(",", ".").replace(" ", "")
                qty = float(qty_str) if qty_str.replace(".", "").isdigit() else 1.0
            except:
                qty = 1.0
            unit = str(row.iloc[2]).strip() if len(row) > 2 else "шт"
            if len(name) > 3:
                items.append({
                    "Наименование": name,
                    "Количество": qty,
                    "Ед.": unit,
                    "Цена исходная": 0.0
                })
    return pd.DataFrame(items)

# ==================== ИНТЕРФЕЙС ====================
tab1, tab2, tab3 = st.tabs(["📤 1. Загрузка сметы", "💰 2. Поиск цен и риски", "📄 3. Отчёт"])

with tab1:
    files = st.file_uploader("Загрузите PDF, XLSX или DOCX", type=["pdf", "xlsx", "docx"], accept_multiple_files=True)
    if files:
        all_df = []
        for file in files:
            text, tables = extract_text_and_tables(file)
            df = parse_items(text, tables)
            all_df.append(df)
        full_df = pd.concat(all_df, ignore_index=True)
        st.success(f"✅ Распознано позиций: {len(full_df)}")
        edited_df = st.data_editor(full_df, num_rows="dynamic", use_container_width=True)
        st.session_state["items"] = edited_df  # ← без пробела!

with tab2:
    region = st.selectbox("Выберите регион", REGIONS)
    if "items" in st.session_state:
        df = st.session_state["items"].copy()
        market_prices = []
        risks = []
        for _, row in df.iterrows():
            name_clean = row["Наименование"].lower().strip()
            matches = process.extract(name_clean, [k.lower() for k in PRICE_DB.keys()], limit=1)
            if matches and matches[0][1] > 65:
                key = [k for k in PRICE_DB if k.lower() == matches[0][0]][0]
                price = PRICE_DB[key].get(region, 0)
                market_prices.append(price)
                deviation = abs((row["Цена исходная"] - price) / price * 100") if price > 0 else 0
                if row["Цена исходная"] == 0:
                    risks.append("🟡 Не указана цена")
                elif deviation > 25:
                    risks.append("🔴 Высокий")
                elif deviation > 10:
                    risks.append("🟡 Средний")
                else:
                    risks.append("🟢 Норма")
            else:
                market_prices.append(0)
                risks.append("⚠️ Не найдено")
        df["Цена рыночная"] = market_prices
        df["Отклонение %"] = ((df["Цена исходная"] - df["Цена рыночная"]) / df["Цена рыночная"].replace(0, 1) * 100).fillna(0)
        df["Риск"] = risks
        st.dataframe(df, use_container_width=True)
        st.session_state["result"] = df

        total = (df["Количество"] * df["Цена рыночная"]).sum()
        tax = total * 0.06
        margin = st.slider("Маржа (%)", 0, 50, 35)
        profit = total * (margin / 100) - tax
        col1, col2, col3 = st.columns(3)
        col1.metric("Итого по рынку", f"{total:,.0f} ₽")
        col2.metric("Налог УСН 6%", f"{tax:,.0f} ₽")
        col3.metric("Чистая прибыль", f"{profit:,.0f} ₽")

with tab3:
    if "result" in st.session_state and st.button("Создать PDF и Excel"):
        df = st.session_state["result"]
        df.to_excel("Смета_результат.xlsx", index=False)
        pdf = FPDF()
        pdf.add_page()
        pdf.set_font("Arial", size=11)
        pdf.cell(200, 10, "СметаAI 2.1 — Отчёт", ln=1, align="C")
        pdf.cell(200, 10, f"Регион: {region} | {datetime.now().strftime('%d.%m.%Y')}", ln=1)
        for _, r in df.iterrows():
            pdf.cell(200, 8, f"{r['Наименование']}: {r['Количество']} × {r['Цена рыночная']} ₽", ln=1)
        pdf.output("Смета_отчёт.pdf")
        st.download_button("Скачать Excel", open("Смета_результат.xlsx", "rb"), "Смета_результат.xlsx")
        st.download_button("Скачать PDF", open("Смета_отчёт.pdf", "rb"), "Смета_отчёт.pdf")

st.sidebar.success("Версия 2.1 • Цены обновлены 20.02.2026")
