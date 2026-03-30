import streamlit as st
import io
import pandas as pd
from openpyxl import Workbook
from openpyxl import load_workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import Font, Border, Side, Alignment

def process_with_openpyxl(uploaded_file, sheet_name):

    # Подготовка таблицы к работе

    df = pd.read_excel(uploaded_file, sheet_name=sheet_name)

    if not df.empty:

        df = df.iloc[1:, 5:7]
        df.columns = ['Откуда', 'Куда']

        # Очистка полученных данных и формирование базы
        # Убираем непечатные символы
        df = df.apply(lambda x: x.str.replace(r'[\r\n\t]', '', regex=True) if x.dtype == "str" else x)

        # Формируем новую таблицу, зеркальную полученной
        df_x = pd.DataFrame({'Куда': df['Куда'], 'Откуда': df['Откуда']})
        df_x.columns = ['Откуда', 'Куда']
        df = pd.concat([df, df_x])

        df['Откуда'] = df['Откуда'].astype(str)
        df['Куда'] = df['Куда'].astype(str)

        # Заполняем таблицу новыми данными

        # Выделяем номер шкафа
        df['Куда'] = '=' + df['Откуда'].str.partition('=')[2]
        # Выделяем номер шкафа из полного номера контакта
        df['Куда'] = df['Куда'].str.partition('-')[0]
        # Удаление лишних пробелов в названии шкафа
        df['Куда'] = df['Куда'].str.replace(' ', '')

        # Выделяем название шкафа
        df['Откуда'] = df['Откуда'].str.partition('=')[0]
        # Удаление лишних пробелов в конце названия шкафа
        df['Откуда'] = df['Откуда'].str.rstrip()

        # Выделяем строки с пустым значением Откуда и Куда
        df_a = df.loc[df['Откуда'] == '']
        df_b = df.loc[df['Куда'] == '']
        df = df.loc[(df['Куда'] != '')]
        df = df.loc[(df['Откуда'] != '')]

        # Очистка повторяющихся значений столбца Откуда
        df.drop_duplicates(subset=['Откуда'], inplace=True)

        # Сборка таблицы
        df = pd.concat([df, df_a])
        df = pd.concat([df, df_b])

        # Смена названий и порядка следования столбцов
        df = pd.DataFrame({'Строка': df.index, 'Номер шкафа': df['Куда'], 'Название шкафа': df['Откуда']})
        df['Строка'] = df['Строка'] + 2

        # Сортируем по номеру шкафа
        df.sort_values(by=['Номер шкафа'], inplace=True)

        # выгружаем результат в файл Excel
        from openpyxl import Workbook
        from openpyxl.utils.dataframe import dataframe_to_rows
        from openpyxl.styles import Font, PatternFill, Border, Side, Alignment

        wb = Workbook()
        ws = wb.active

        # добавим пустой пробел перед знаком =, чтобы Excel не считал значение формулой
        df['Номер шкафа'] = '\u200b' + df['Номер шкафа']

        # заполняем ячейки из таблицы
        for r in dataframe_to_rows(df, index=False, header=True):
            ws.append(r)

        # зададим ширину столбцов 20 единиц
        ws.column_dimensions['A'].width = 10
        ws.column_dimensions['B'].width = 20
        ws.column_dimensions['C'].width = 40

        # зададим стиль первого ряда - заголовка таблицы
        # Создание стиля шрифта - жирный
        bold_font = Font(bold=True, color="000000")  # Жирный, черный

        # Применение стилей к ячейке
        cell_A1 = ws['A1']
        cell_A1.font = bold_font
        cell_A1.alignment = Alignment(horizontal='center', vertical='center')  # Центрирование

        cell_B1 = ws['B1']
        cell_B1.font = bold_font
        cell_B1.alignment = Alignment(horizontal='center', vertical='center')  # Центрирование

        cell_C1 = ws['C1']
        cell_C1.font = bold_font
        cell_C1.alignment = Alignment(horizontal='center', vertical='center')  # Центрирование

        # запись результата в буфер
        output = io.BytesIO()
        wb.save(output)
        return output.getvalue()


# --- Интерфейс Streamlit ---
st.title("Выделение номера шкафа")

uploaded_file = st.file_uploader("Загрузите Excel", type=['xlsx'])

if uploaded_file is not None:
    wb_temp = load_workbook(uploaded_file, read_only=True)
    sheets = wb_temp.sheetnames
    selected_sheet = st.selectbox("Выберите лист:", sheets)

    if st.button("✨ Обработать файл"):
        # Важно: для openpyxl нужно сбросить указатель файла
        uploaded_file.seek(0)
        result = process_with_openpyxl(uploaded_file, selected_sheet)

        st.download_button(
            label="📥 Скачать готовый файл",
            data=result,
            file_name="Шкафы.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
