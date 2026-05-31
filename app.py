import streamlit as st
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

# 🔹 1. Инициализация сессии (хранит файлы между перезапусками)
if "generated_files" not in st.session_state:
    st.session_state.generated_files = []

# ================= ТВОЯ ЛОГИКА =================
NAMECOLUMN = ['Номер матча', 'Корт', 'Команда 1', 'VS', 'Команда 2', 'Судит', 'Результат']

dict_format = {
    3: "1 3 2\n3 2 1\n2 1 3",
    4: "1 2 3\n3 4 2\n1 3 4\n2 4 3\n2 3 1\n1 4 2",
    5: "1 2 5\n3 4 1\n1 5 4\n2 3 5\n1 4 3\n2 5 4\n1 3 2\n4 5 3\n2 4 1\n3 5 2",
    6: "1 2 5\n3 4 6\n5 6 2\n1 4 3\n2 5 4\n3 6 1\n1 5 3\n4 6 2\n2 3 4\n1 6 5\n5 3 6\n2 4 1\n1 3 4\n6 2 5\n4 5 3"
}


def convert_to_bytes(xl, name, title, format_str):
    wb = Workbook()
    sheet = wb.active

    thin = Side(border_style='thick')
    border_style = Border(left=thin, right=thin, top=thin, bottom=thin)

    # Заголовок
    sheet["A1"] = title + ' ' + name
    sheet['A1'].alignment = Alignment(horizontal='center', vertical="center", wrap_text=True)
    sheet['A1'].font = Font(size=25, name='DemiBold', bold=True)
    sheet['A1'].border = border_style

    # Шапка таблицы
    for i in range(7):
        sheet[f"{chr(65 + i)}2"] = NAMECOLUMN[i]
        sheet[f"{chr(65 + i)}2"].alignment = Alignment(horizontal='center', vertical="center", wrap_text=True)
        sheet[f"{chr(65 + i)}2"].font = Font(size=13, name='DemiBold', bold=True)
        sheet[f"{chr(65 + i)}2"].fill = PatternFill(start_color="999999", end_color="999999", fill_type="solid")
        sheet[f"{chr(65 + i)}2"].border = border_style

    # Данные матчей
    last_row = 2
    for row_idx, row_data in enumerate(xl):
        for col_idx, cell_value in enumerate(row_data):
            if col_idx >= 9: continue
            cell_coord = f"{chr(65 + col_idx)}{row_idx + 3}"
            sheet[cell_coord] = cell_value
            sheet[cell_coord].alignment = Alignment(horizontal='center', vertical="center", wrap_text=True)
            sheet[cell_coord].border = border_style

            if col_idx == 0:
                sheet[cell_coord].font = Font(size=11, name='DemiBold', bold=True)
                sheet[cell_coord].fill = PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
            else:
                sheet[cell_coord].font = Font(size=11, name='Arial')

            if col_idx in [6, 7, 8]:  # Результат
                sheet[cell_coord].font = Font(size=13, name='DemiBold', bold=True)
            if col_idx == 3:  # VS
                sheet[cell_coord].font = Font(size=13, name='DemiBold', color='FF0016', bold=True)
        last_row = row_idx + 3

    # Футер с форматом
    footer_row = last_row + 1
    sheet[f"A{footer_row}"] = 'Формат: ' + format_str
    sheet[f"A{footer_row}"].alignment = Alignment(horizontal='center', vertical="center")
    sheet[f"A{footer_row}"].fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    sheet[f"A{footer_row}"].border = border_style
    sheet[f"A{footer_row}"].font = Font(size=13, name='DemiBold', bold=True)

    # Объединение ячеек
    sheet.merge_cells("A1:I1")
    sheet.merge_cells("G2:I2")
    sheet.merge_cells(f"A{footer_row}:I{footer_row}")

    # Размеры колонок
    sheet.column_dimensions['C'].width = 24
    sheet.column_dimensions['E'].width = 24
    sheet.column_dimensions['F'].width = 24
    sheet.column_dimensions['B'].width = 9
    sheet.column_dimensions['D'].width = 9
    sheet.column_dimensions['G'].width = 9
    sheet.column_dimensions['I'].width = 9
    sheet.column_dimensions['A'].width = 10
    sheet.column_dimensions['H'].width = 6

    # Размеры строк
    for i in range(3 + len(xl)):
        sheet.row_dimensions[i + 1].height = 38

    # 🔥 Сохраняем в память
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    return buffer


# ================= КОНЕЦ ЛОГИКИ =================


# ================= ИНТЕРФЕЙС =================
st.set_page_config(page_title="Генератор Excel", page_icon="📊", layout="centered")

st.title("📊 Генератор группового этапа")
st.caption("Выбери параметры, введи команды и скачай файлы")

col1, col2 = st.columns(2)
with col1:
    type_league = st.selectbox("Тип", ["ММ", "ЖЖ", "МЖ"])
with col2:
    q_in_all_groups = st.text_input("Количество в каждой лиге", value='4-3-3-3')

format_groups = st.selectbox("Формат", ['1/11', '1/15', '1/21', '2/15/11', '2/21/15', '3/11', '3/15', '3/21'])
teams_input = st.text_area("Команды (каждая с новой строки)", height=150)

# 🔹 2. Кнопка генерации
if st.button("🚀 Сгенерировать файлы", type="primary"):
    errors = []

    # Валидация количества групп
    try:
        rows_count = [int(x.strip()) for x in q_in_all_groups.split("-") if x.strip()]
    except ValueError:
        errors.append("❌ Неверный формат количества. Используй числа через дефис: 4-3-3")

    teams_list = [t.strip() for t in teams_input.split("\n") if t.strip()]

    if not errors and sum(rows_count) != len(teams_list):
        errors.append(
            f"❌ Сумма команд в группах ({sum(rows_count)}) не совпадает с количеством введённых команд ({len(teams_list)})")

    if not errors:
        for count in rows_count:
            if count not in dict_format or not dict_format[count].strip():
                errors.append(f"❌ Формат для {count} команд не поддерживается (доступно только 3 и 4)")
                break

    if errors:
        for e in errors:
            st.error(e)
        st.session_state.generated_files = []  # Очищаем старые файлы при ошибке
        st.stop()

    with st.spinner("Генерирую файлы..."):
        generated = []
        temp_teams = list(teams_list)  # Копия списка, чтобы не ломать оригинал

        for en, count in enumerate(rows_count):
            teams_now = temp_teams[:count]
            temp_teams = temp_teams[count:]

            mock_data = []
            array = dict_format[count].split("\n")
            for j, match in enumerate(array):
                cols = [int(r) - 1 for r in match.split()]
                mock_data.append([
                    str(j + 1),
                    "",
                    teams_now[cols[0]],
                    "VS",
                    teams_now[cols[1]],
                    teams_now[cols[2]],
                    "", "", ""
                ])

            file_name = f"{type_league}_Группа_{en + 1}"
            buf = convert_to_bytes(
                xl=mock_data,
                name=file_name,
                title="",
                format_str=format_groups
            )
            generated.append({
                "buffer": buf,
                "filename": f"{file_name}.xlsx",
                "label": f"📥 Скачать {file_name}.xlsx"
            })

        st.session_state.generated_files = generated
        st.success("✅ Все файлы готовы к скачиванию!")

# 🔹 3. Кнопки скачивания (ВНЕ блока генерации!)
if st.session_state.generated_files:
    st.divider()
    for file_info in st.session_state.generated_files:
        st.download_button(
            label=file_info["label"],
            data=file_info["buffer"],
            file_name=file_info["filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )