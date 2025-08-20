import streamlit as st
import openpyxl
import datetime
import io
import pandas as pd

st.set_page_config(page_title="Комплекты ЧЗ", layout="wide")
st.title("📦 Формирование комплектов (Честный Знак)")

if "komplekty" not in st.session_state:
    st.session_state.komplekty = {}
if "current_set" not in st.session_state:
    st.session_state.current_set = None

def active_info():
    if st.session_state.current_set:
        st.info(f"Текущий комплект: **{st.session_state.current_set}**")
    else:
        st.info("Сейчас нет активного комплекта. Первое сканирование начнёт новый комплект.")

active_info()

with st.form(key="scan_form", clear_on_submit=True):
    code = st.text_input("Сканируйте код (или введите) и нажмите Enter", key="scan_input")
    submitted = st.form_submit_button("Добавить / Начать комплект")

if submitted:
    code = (code or "").strip()
    if not code:
        st.warning("Пустой код — попробуйте ещё раз.")
    else:
        if st.session_state.current_set is None:
            st.session_state.current_set = code
            st.session_state.komplekty[code] = []
            st.success(f"Создан новый комплект: {code}. Теперь сканируйте товары для него.")
        else:
            st.session_state.komplekty[st.session_state.current_set].append(code)
            st.success(f"Добавлен товар {code} в комплект {st.session_state.current_set}.")

col1, col2, col3 = st.columns([1,1,1])
with col1:
    if st.button("✅ Завершить комплект"):
        if st.session_state.current_set:
            st.success(f"Комплект {st.session_state.current_set} завершён.")
            st.session_state.current_set = None
        else:
            st.warning("Нет активного комплекта.")
with col2:
    if st.button("🗑 Удалить последний в активном комплекте"):
        cs = st.session_state.current_set
        if cs and st.session_state.komplekty.get(cs):
            removed = st.session_state.komplekty[cs].pop()
            st.info(f"Удалён последний код: {removed}")
        else:
            st.warning("Нет элемента для удаления или нет активного комплекта.")
with col3:
    if st.button("🧹 Очистить все данные (все комплекты)"):
        st.session_state.komplekty = {}
        st.session_state.current_set = None
        st.warning("Все данные удалены.")

st.subheader("📋 Текущие комплекты")
if st.session_state.komplekty:
    rows = []
    for k, v in st.session_state.komplekty.items():
        rows.append({"ШК комплекта": k, "Составляющие (маркировка)": ", ".join(v)})
    df = pd.DataFrame(rows)
    st.dataframe(df, use_container_width=True)
else:
    st.write("Пока нет комплектов.")

if st.session_state.komplekty:
    output = io.BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Комплекты"
    ws.append(["ШК комплекта", "Составляющие (маркировка)"])
    for set_code, items in st.session_state.komplekty.items():
        ws.append([set_code, ", ".join(items)])
    wb.save(output)
    output.seek(0)

    st.download_button(
        label="💾 Скачать Excel",
        data=output,
        file_name=f"komplekty_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
