import streamlit as st
import pandas as pd
from datetime import datetime
import pdfplumber
from docx import Document
from fpdf import FPDF
from fuzzywuzzy import process
import plotly.express as px

st.set_page_config(page_title="СметаAI 2.1", layout="wide")
st.title("🚀 СметаAI 2.1 — Автоматический расчёт смет")
st.markdown("Для ИП на УСН 6% • Актуально на 20 февраля 2026")

REGIONS = ["Москва", "Санкт-Петербург", "Краснодарский край", "Московская область", "Другие регионы РФ"]

PRICE_DB = {
    "окно пвх": {"Москва": 11900, "Санкт-Петербург": 11200, "Краснодарский край": 10500, "Московская область": 11500, "Другие регионы РФ": 9800},
    "гипсокартон": {"Москва": 560, "Санкт-Петербург": 540, "Краснодарский край": 510, "Московская область": 550, "Другие регионы РФ": 490},
    "линолеум": {"Москва": 720, "Санкт-Петербург": 690, "Краснодарский край": 650, "Московская область": 700, "Другие регионы РФ": 620},
    "плитка": {"Москва": 1480, "Санкт-Петербург": 1390, "Краснодарский край": 1280, "Московская область": 1420, "Другие регионы РФ": 1250},
    "доска": {"Москва": 19200, "Санкт-Петербург": 17800, "Краснодарский край": 17200, "Московская область": 18500, "Другие регионы РФ": 16800},
    "кабель": {"Москва": 145, "Санкт-Петербург": 138, "Краснодарский край": 132, "Московская область": 142, "Другие регионы РФ": 130},
    "унитаз": {"Москва": 8500, "Санкт-Петербург": 7800, "Краснодарский край": 7200, "Московская область": 8100, "Другие регионы РФ": 6900},
    "профиль": {"Москва": 320, "Санкт-Петербург": 305, "Краснодарский край": 290, "Московская область": 315, "Другие регионы РФ": 280},
}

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
    return text, [t for t in tables if not t.empty]

def parse_items(text, tables):
    items = []
    for table in tables:
        for _, row in table.iterrows():
            name = str(row.iloc[0]).strip() if len(row) > 0 else ""
            try:
                qty = float(str(row.iloc[1]).replace(",", ".").replace(" ", "")) if len(row) > 1 else 1.0
            except:
                qty = 1.0
            unit = str(row.iloc[2]).strip() if len(row) > 2 else "шт"
            if len(name) > 3:
                items.append({"Наименование": name, "Количество": qty, "Ед.": unit, "Цена исходная": 0.0})
    return pd.DataFrame(items)

tab1, tab2, tab3 = st.tabs(["📤 1. Загрузка сметы", "💰 2. Поиск цен", "📄 3. Отчёт"])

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
        st.session_state["items"] = edited_df

with tab2:
    region = st.selectbox("Выберите регион", REGIONS)
    if "items" in st.session_state:
        df = st.session_state["items"].copy()
        market_prices = []
        risks = []
        for _, row in df.iterrows():
            name_clean = row["Наименование"].lower()
            match = process.extractOne(name_clean, list(PRICE_DB.keys()))
            if match and match[1] > 65:
                price = PRICE_DB[match[0]].get(region, 0)
                market_prices.append(price)
                deviation = abs((row["Цена исходная"] - price) / price * 100) if price > 0 else 0
                if deviation > 25:
                    risks.append("🔴 Высокий")
                elif deviation > 10:
                    risks.append("🟡 Средний")
                else:
                    risks.append("🟢 Норма")
            else:
                market_prices.append(0)
                risks.append("⚠️ Не найдено")
        df["Цена рыночная"] = market_prices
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
    if "result" in st.session_state and st.button("Создать Excel"):
        df = st.session_state["result"]
        df.to_excel("Смета_результат.xlsx", index=False)
        with open("Смета_результат.xlsx", "rb") as f:
            st.download_button("📥 Скачать Excel", f, "Смета_результат.xlsx")
