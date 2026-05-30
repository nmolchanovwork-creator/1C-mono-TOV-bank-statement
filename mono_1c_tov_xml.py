import streamlit as st
import pandas as pd
import re
from datetime import datetime
import io

st.set_page_config(page_title="Конвертер Mono -> 1C", layout="centered")

st.title("🔄 Конвертер виписки Monobank ➡️ 1С")
st.write("Завантажте оригінальну виписку з банку. Програма сама знайде реквізити та розпізнає формат (ТОВ/ФОП).")

uploaded_file = st.file_uploader("📥 Завантажте виписку Excel або CSV", type=["xlsx", "xlsm", "xls", "csv"])

if uploaded_file:
    try:
        if uploaded_file.name.endswith('.csv'):
            # Додаємо обробку кодувань, оскільки CSV від банку можуть бути у cp1251 або utf-8
            try:
                df = pd.read_csv(uploaded_file, header=None, dtype=str, encoding='utf-8')
            except UnicodeDecodeError:
                uploaded_file.seek(0)
                df = pd.read_csv(uploaded_file, header=None, dtype=str, encoding='cp1251')
        else:
            df = pd.read_excel(uploaded_file, header=None, dtype=str)

        header_text = str(df.iloc[0, 0])
        
        # Універсальна перевірка для ТОВ ("Список транзакцій...") та ФОП ("Виписка...")
        is_mono_export = "Список транзакцій" in header_text or "Виписка" in header_text

        company_name, company_iban, company_inn = "", "", ""
        data_start_idx = 0

        # --- РОЗПІЗНАВАННЯ РЕКВІЗИТІВ ---
        if is_mono_export:
            # Шукаємо назву компанії до першої коми
            name_match = re.search(r"^(.*?),\s*(?:Виписка|Список транзакцій)", header_text)
            iban_match = re.search(r"(UA\d{27})", header_text)
            
            if name_match: 
                # Очищаємо від подвійних лапок, які часто бувають у назвах ТОВ
                company_name = name_match.group(1).replace('""', '"').strip()
            if iban_match: 
                company_iban = iban_match.group(1)
            
            # Шукаємо рядок, де починаються заголовки колонок
            for i in range(5):
                if "Дата" in str(df.iloc[i, 0]):
                    data_start_idx = i + 1
                    break
        else:
            company_name = str(df.iloc[0, 1]).strip() if pd.notna(df.iloc[0, 1]) else ""
            company_iban = str(df.iloc[1, 1]).strip() if pd.notna(df.iloc[1, 1]) else ""
            company_inn = str(df.iloc[2, 1]).replace(" ", "").strip() if pd.notna(df.iloc[2, 1]) else ""
            data_start_idx = 4

        st.markdown("---")
        
        # --- РОЗУМНИЙ ІНТЕРФЕЙС ---
        if company_name and company_iban:
            st.success(f"✅ **Розпізнано автоматично:**\n* **Компанія:** {company_name}\n* **Рахунок:** {company_iban}")
        else:
            st.warning("⚠️ Не вдалося автоматично розпізнати назву та рахунок.")
            company_name = st.text_input("Назва компанії (Власник)", value=company_name)
            company_iban = st.text_input("IBAN рахунку", value=company_iban)

        user_inn = st.text_input("📝 Введіть ЄДРПОУ (ІНН) вашої компанії *", value=company_inn, placeholder="Наприклад: 31316718")
        
        # --- ГЕНЕРАЦІЯ ФАЙЛУ ---
        if st.button("🚀 Згенерувати файл для 1С (XML)", type="primary"):
            
            if not user_inn or len(user_inn) < 8:
                st.error("❌ Будь ласка, введіть коректний ЄДРПОУ/ІНН (мінімум 8 цифр).")
                st.stop()
            if not company_iban.startswith("UA") or len(company_iban) < 29:
                st.error("❌ Перевірте правильність IBAN.")
                st.stop()

            company_mfo = company_iban[4:10]

            data_df = df.iloc[data_start_idx:].copy()
            data_df = data_df[data_df[0].notna() & (data_df[0].str.strip() != "")]

            if data_df.empty:
                st.warning("❌ Не знайдено рядків з транзакціями.")
                st.stop()

            try:
                date_col_idx = 0 if is_mono_export else 1
                dates_parsed = pd.to_datetime(data_df[date_col_idx], dayfirst=True, errors='coerce').dropna()
                first_date = dates_parsed.min().strftime("%Y-%m-%d")
                last_date = dates_parsed.max().strftime("%Y-%m-%d")
            except:
                first_date = last_date = datetime.now().strftime("%Y-%m-%d")

            xml_lines = []
            xml_lines.append('<?xml version="1.0" encoding="Windows-1251"?>')
            xml_lines.append('<_1CClientBankExchange>')
            xml_lines.append('  <ВерсияФормата>2.00</ВерсияФормата>')
            xml_lines.append('  <Отправитель>Excel</Отправитель>')
            xml_lines.append(f'  <ДатаСоздания>{datetime.now().strftime("%Y-%m-%d")}</ДатаСоздания>')
            xml_lines.append(f'  <ДатаНачала>{first_date}</ДатаНачала>')
            xml_lines.append(f'  <ДатаКонца>{last_date}</ДатаКонца>')
            xml_lines.append(f'  <РасчСчет>{company_iban}</РасчСчет>')

            doc_num = 1
            for index, row in data_df.iterrows():
                if is_mono_export:
                    raw_date = str(row[0]).split()[0]
                    date_val = pd.to_datetime(raw_date, dayfirst=True, errors='coerce').strftime("%Y-%m-%d")
                    details = str(row[3]).strip() if pd.notna(row[3]) else ""
                    cont_name = str(row[4]).strip() if pd.notna(row[4]) else ""
                    cont_inn = str(row[5]).replace(" ", "").strip() if pd.notna(row[5]) else ""
                    cont_iban = str(row[6]).replace(" ", "").strip() if pd.notna(row[6]) else ""
                    
                    amount_str = str(row[7]).replace(',', '.').strip()
                    try: amount = float(amount_str)
                    except: continue
                    
                    is_income = amount > 0
                    abs_amount = "{:.2f}".format(abs(amount))
                    current_doc_num = str(doc_num)
                else:
                    current_doc_num = str(row[0]).strip()
                    date_val = pd.to_datetime(row[1], dayfirst=True, errors='coerce').strftime("%Y-%m-%d")
                    income_val = str(row[2]).replace(',', '.').strip() if pd.notna(row[2]) else ""
                    expense_val = str(row[3]).replace(',', '.').strip() if pd.notna(row[3]) else ""
                    details = str(row[4]).strip() if pd.notna(row[4]) else ""
                    cont_inn = str(row[5]).replace(" ", "").strip() if pd.notna(row[5]) else ""
                    cont_name = str(row[6]).strip() if pd.notna(row[6]) else ""
                    cont_iban = str(row[7]).strip() if pd.notna(row[7]) else ""
                    
                    is_income = bool(income_val and income_val != "0" and income_val.lower() != "nan")
                    abs_amount = income_val if is_income else expense_val

                if not cont_inn.isdigit(): cont_inn = ""
                cont_mfo = cont_iban[4:10] if len(cont_iban) >= 10 else ""

                xml_lines.append('  <СекцияДокумент>')
                xml_lines.append(f'    <Номер>{current_doc_num}</Номер>')
                xml_lines.append(f'    <Дата>{date_val}</Дата>')

                if not is_income:
                    # ВИТРАТИ (Вихідні платежі)
                    xml_lines.append(f'    <Сумма>{abs_amount}</Сумма>')
                    xml_lines.append(f'    <Плательщик>{company_name}</Плательщик>')
                    xml_lines.append(f'    <ПлательщикОКПО>{user_inn}</ПлательщикОКПО>')
                    xml_lines.append(f'    <ПлательщикСчет>{company_iban}</ПлательщикСчет>')
                    xml_lines.append(f'    <ПлательщикМФО>{company_mfo}</ПлательщикМФО>')
                    xml_lines.append(f'    <Получатель>{cont_name}</Получатель>')
                    if cont_inn: xml_lines.append(f'    <ПолучательОКПО>{cont_inn}</ПолучательОКПО>')
                    xml_lines.append(f'    <ПолучательСчет>{cont_iban}</ПолучательСчет>')
                    xml_lines.append(f'    <ПолучательМФО>{cont_mfo}</ПолучательМФО>')
                else:
                    # НАДХОДЖЕННЯ (Вхідні платежі)
                    xml_lines.append(f'    <Сумма>{abs_amount}</Сумма>')
                    xml_lines.append(f'    <Плательщик>{cont_name}</Плательщик>')
                    if cont_inn: xml_lines.append(f'    <ПлательщикОКПО>{cont_inn}</ПлательщикОКПО>')
                    xml_lines.append(f'    <ПлательщикСчет>{cont_iban}</ПлательщикСчет>')
                    xml_lines.append(f'    <ПлательщикМФО>{cont_mfo}</ПлательщикМФО>')
                    xml_lines.append(f'    <Получатель>{company_name}</Получатель>')
                    xml_lines.append(f'    <ПолучательОКПО>{user_inn}</ПолучательОКПО>')
                    xml_lines.append(f'    <ПолучательСчет>{company_iban}</ПолучательСчет>')
                    xml_lines.append(f'    <ПолучательМФО>{company_mfo}</ПолучательМФО>')

                xml_lines.append(f'    <НазначениеПлатежа>{details}</НазначениеПлатежа>')
                xml_lines.append('  </СекцияДокумент>')
                doc_num += 1

            xml_lines.append('</_1CClientBankExchange>')

            xml_content = "\r\n".join(xml_lines)
            encoded_xml = xml_content.encode('windows-1251', errors='replace')
            
            st.success(f"🎉 Готово! Оброблено транзакцій: {doc_num - 1}")
            
            now_str = datetime.now().strftime("%d%m%Y_%H%M%S")
            st.download_button(
                label="📥 Завантажити файл для 1С (.xml)",
                data=encoded_xml,
                file_name=f"Виписка_MONO_{now_str}.xml",
                mime="application/xml",
                type="primary"
            )
            
    except Exception as e:
        st.error(f"❌ Сталася помилка при обробці: {e}")
