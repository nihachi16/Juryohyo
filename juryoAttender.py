import flet as ft
import openpyxl

import openpyxl.styles
import openpyxl.utils

def find_latest_non_empty_row(sheet, column):
    """
    指定されたシートの指定された列を下端から探索し、
    文字列が存在する最後の行番号を返す。
    """
    # for row in range(1700, 0, -1):
    #     print("\rprocessing row: " + str(row) + "         ", end=" ")
    #     if sheet[f'{column}{row}'].value is not None:
    #         return row
    column = openpyxl.utils.column_index_from_string(column)
    for row_cells in sheet.iter_rows(min_row=1, max_row=sheet.max_row, max_col=column, min_col=column):
        row_number = row_cells[0].row
        # print(f"\rprocessing row: {row_number}         ", end=" ")
        if row_cells[0].value is None:
            return row_number
    return None

def get_latest_values(sheet, row_latest_num, num_rows=20):
    """
    指定された行番号から上に向かって指定された行数分の
    A,B,C,D,E,F列の値を2次元配列として取得する。
    値はstr型で格納する。
    """
    latest_values = []
    for row in sheet.iter_rows(min_row=row_latest_num - num_rows,
                               max_row=row_latest_num - 1,
                               min_col=1, max_col=6,
                               values_only=True):
        # print("\rprocessing row: " + str(row_latest_num - num_rows) + "         ", end=" ")
        # Noneを空文字列に変換し、行の値をリストに追加する
        row_values = [str(cell_value) if cell_value is not None else '' for cell_value in row]
        latest_values.append(row_values)
        row_latest_num -= 1  # 行番号をデクリメント
    return latest_values

def load_last_5rows():
    wb = openpyxl.load_workbook('重量表_3.1.0.xlsx', read_only=True)
    sheet = wb['登録一覧']
    print("loading table..")
    row_latest_num = find_latest_non_empty_row(sheet,'B')
    print("latest row found")
    latest_values = get_latest_values(sheet, row_latest_num)
    print("latest 5 rows retrieved")
    wb.close()
    return latest_values

def add_new_row(write_data):
    meiryo_font = openpyxl.styles.Font(name='メイリオ')
    wb = openpyxl.load_workbook('重量表_3.1.0.xlsx', read_only=False)
    sheet = wb['登録一覧']
    row_latest_num = find_latest_non_empty_row(sheet, 'B')
    for r in range(len(write_data)):
        for i, value in enumerate(write_data[r]):
            cell = sheet.cell(row=row_latest_num, column=i+1)
            cell.value = value
            cell.font = meiryo_font
    print("new row appended")
    wb.save('重量表_3.1.0.xlsx')
    print("file saved")
    wb.close()

def containar_text(text, width):
    return ft.Container(content=ft.Text(text), alignment=ft.alignment.center, width=width, margin=-10, padding=-20)

def containar_text_left(text, width):
    return ft.Container(content=ft.Text(text), alignment=ft.alignment.center_left, width=width, margin=-10, padding=-20)

def create_suggest(num_rows=500):
    global past_row_no
    past_row_no = 0
    wb = openpyxl.load_workbook('重量表_3.1.0.xlsx', read_only=False)
    sheet = wb['登録一覧']
    print("loading suggest..")
    row_latest_num = find_latest_non_empty_row(sheet,'B')
    sug_values = []
    for row in sheet.iter_rows(min_row=row_latest_num - num_rows,
                               max_row=row_latest_num - 1,
                               min_col=2, max_col=2,
                               values_only=True):
        # print("\rprocessing row: " + str(row_latest_num - num_rows) + "         ", end=" ")
        # Noneを空文字列に変換し、行の値をリストに追加する
        row_values = str(row[0]).split() if row[0] is not None else ''
        sug_values.append(row_values)
        row_latest_num -= 1  # 行番号をデクリメント
    print("done loading suggest")
    return sug_values


def main(page: ft.Page):
    
    global latest_values
    latest_values = load_last_5rows()
    
    width_0 = 20
    width_1 = 650
    width_2 = 52
    width_3 = 52
    
    latest_table = ft.DataTable(
        width=1160,
        
        columns=[
            ft.DataColumn(containar_text("通番",width_0)),
            ft.DataColumn(containar_text("車名",width_1)),
            ft.DataColumn(containar_text("カタログ番号",width_2)),
            ft.DataColumn(containar_text("分類",width_3)),
            ft.DataColumn(containar_text("製造国",width_3)),
            ft.DataColumn(containar_text("スケール",width_3)),
            
        ],
        rows=[
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-5][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-5][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-5][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-5][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-5][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-5][5],width_3)),
                ]
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-4][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-4][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-4][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-4][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-4][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-4][5],width_3)),
                ]
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-3][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-3][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-3][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-3][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-3][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-3][5],width_3)),
                ]
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-2][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-2][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-2][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-2][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-2][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-2][5],width_3)),
                ]
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-1][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-1][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-1][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-1][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-1][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-1][5],width_3)),
                ]
            ),
        ]
    )
    print("table created")

    sug_values = create_suggest()

    global past_row_no
    past_row_no = 0
    def on_key_press(e: ft.KeyboardEvent):
        global latest_values
        global past_row_no
        # print(e.key)
        if e.key == "Arrow Up":
            if past_row_no > -20:
                past_row_no -= 1
            else:
                past_row_no = -20
            txt_car_name.value = latest_values[past_row_no][1]
            txt_cata_no.value = latest_values[past_row_no][2]
            txt_genre.value = latest_values[past_row_no][3]
            txt_country.value = latest_values[past_row_no][4]
            txt_scale.value = latest_values[past_row_no][5]
        elif e.key == "Arrow Down":
            if past_row_no < 19:
                past_row_no += 1
            else:
                past_row_no = 19
            txt_car_name.value = latest_values[past_row_no][1]
            txt_cata_no.value = latest_values[past_row_no][2]
            txt_genre.value = latest_values[past_row_no][3]
            txt_country.value = latest_values[past_row_no][4]
            txt_scale.value = latest_values[past_row_no][5]
        # print(past_row_no)
        page.update()
    
    def append_latest_value(e):
        global latest_values
        global past_row_no
        past_row_no = 0
        # car_name = str(txt_series_name.value) + " " + str(txt_car_name.value)
        car_name = str(txt_car_name.value)
        write_data = [txt_serial_no.value,car_name,txt_cata_no.value,txt_genre.value,txt_country.value,txt_scale.value]
        if write_data[1] != " ":
            print(write_data)
            latest_values.append(write_data)
            new_row = [ft.DataRow(
                    cells=[
                        ft.DataCell(containar_text(write_data[0],width_0)),
                        ft.DataCell(containar_text_left(write_data[1],width_1)),
                        ft.DataCell(containar_text(write_data[2],width_2)),
                        ft.DataCell(containar_text(write_data[3],width_3)),
                        ft.DataCell(containar_text(write_data[4],width_3)),
                        ft.DataCell(containar_text(write_data[5],width_3)),
                    ]
                )]
            latest_table.rows.extend(new_row)
            latest_table.rows.pop(0)
            latest_table.update()
            page.update()
            append_main_table()
        else:
            print("no value")

    def on_classification_input(e):
        # 分類のTextFieldの入力が変更されたときに呼ばれる関数
        classification_value = txt_genre.value
        if classification_value.lower() == "s":
            txt_genre.value = "初特"
            page.update()

    # def on_maker_input(e):
    #     # メーカーのTextFieldの入力が変更されたときに呼ばれる関数
    #     maker_value = txt_car_name.value
    #     if maker_value == "トミカリミテッド":
    #         txt_genre.value = "TL"
    #     elif maker_value == "トミカリミテッドヴィンテージ":
    #         txt_genre.value = "TLV"
    #     elif maker_value == "トミカリミテッドヴィンテージネオ":
    #         txt_genre.value = "TLVN"
    #     elif maker_value == "AEON":
    #         txt_genre.value = "AEON"
    #     else:
    #         txt_genre.value = ""
    #     page.update()

    def on_classification_focus(e):
        # 分類のTextFieldにフォーカスが当たったときに呼ばれる関数
        maker_value = txt_car_name.value
        if "トミカリミテッドヴィンテージネオ" in maker_value:
            txt_genre.value = "TLVN"
        elif "トミカリミテッドヴィンテージ" in maker_value and "ネオ" not in maker_value:
            txt_genre.value = "TLV"
        elif "トミカリミテッド" in maker_value and "ヴィンテージ" not in maker_value:
            txt_genre.value = "TL"
        elif "AEON" in maker_value:
            txt_genre.value = "AEON"
        else:
            txt_genre.value = ""
        page.update()

    
    def append_main_table():
        global latest_values
        global past_row_no
        past_row_no = 0
        write_data = latest_values[5:]
        txt_serial_no.value = int(latest_values[-1][0])+1
        txt_car_name.value=txt_cata_no.value=txt_genre.value=txt_scale.value = ""
        txt_country.value = "V"
        add_new_row(write_data)
        print("append prosess done")
        page.update()

    def clear_form(e):
        global past_row_no
        past_row_no = 0
        txt_serial_no.value = int(latest_values[-1][0])+1
        txt_car_name.value=txt_cata_no.value=txt_genre.value=txt_scale.value = ""
        txt_country.value = "V"
        print("form cleared")
        page.update()

    # def inheritance_series(e):
    #     global latest_values
    #     value_temp = str(latest_values[-1][1])
    #     value_temp_list = value_temp.split(" ")
        
    #     for i in value_temp:
    #         if value_temp_list[i] == "スズキ":
    #             concatenated_string = "".join(value_temp_list[:i])
    #     # txt_series_name.value = concatenated_string
    #     print("series name inherited")

    def set_shotoku(e):
        page.update()

    def txt_car_name_changed(e):
        global past_row_no
        past_row_no = 0
        query = e.control.value.strip()
        suggestions.controls.clear()

        if query:
            # スペースで区切られた単語のリストを取得
            query_words = query.split(' ')
            last_word = query_words[-1].lower()

            # 重複を避けるためのセット
            suggested_words_set = set()

            # 最後の単語に基づいてサジェストをフィルタリング
            for word_list in sug_values:
                for i, word in enumerate(word_list):
                    if last_word in word.lower():
                        # 一致する単語の次の単語をサジェストリストに追加
                        if i + 1 < len(word_list):
                            next_word = word_list[i]
                            if len(next_word) >= 2 and next_word not in suggested_words_set:
                                suggested_words_set.add(next_word)
                                suggestion = ' '.join([next_word])
                                btn = ft.TextButton(suggestion, on_click=suggestion_clicked)
                                suggestions.controls.append(btn)
                        break

        page.update()

    def suggestion_clicked(e):
        if txt_car_name.value.split()[-1].lower() in e.control.text.lower():
            exist = ' '.join(map(str, txt_car_name.value.split()[:-1]))
            if exist.lower() == txt_car_name.value.lower():
                exist = ""
            txt_car_name.value = exist + " " + e.control.text + " "
        if txt_car_name.value.startswith(" "):
                txt_car_name.value = txt_car_name.value[1:]
        suggestions.controls.clear()
        page.update()

    # print(latest_values)
    txt_serial_no = ft.TextField(label="通番", value=int(latest_values[-1][0])+1, border=ft.InputBorder.UNDERLINE, width=45, text_align=ft.TextAlign.CENTER, read_only=True)
    # txt_series_name = ft.TextField(label="シリーズ名", border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.LEFT, width=285)
    txt_car_name = ft.TextField(label="メーカ、車名", on_change=txt_car_name_changed, border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.LEFT, width=695)
    txt_cata_no = ft.TextField(label="カタログ番号", on_focus=on_classification_focus, border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    txt_genre = ft.TextField(label="分類", on_change=on_classification_input, border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    txt_country = ft.TextField(value="V", label="製造国", border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    txt_scale = ft.TextField(label="スケール", border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    suggestions = ft.Column()
    

    
    def on_hover_cyan(e):
        e.control.bgcolor = ft.colors.CYAN_100 if e.data == "true" else ft.colors.CYAN_50
        e.control.update()

    def on_hover_pink(e):
        e.control.bgcolor = ft.colors.PINK_100 if e.data == "true" else ft.colors.PINK_50
        e.control.update()
    
    page.title = "新規登録@重量表"
    page.window_width = 1200  # 幅
    page.window_height = 520  # 高さ
    # page.window_top = 100  # 位置(TOP)
    # page.window_left = 240  # 位置(LEFT)
    page.on_keyboard_event = on_key_press
    page.add(
        ft.Container(
            ft.Row(
                controls=[
                    latest_table, 
                ],  
                alignment="center",
            ),
            bgcolor="#f9f9fb", 
            
            border_radius=10, 
            shadow=ft.BoxShadow(spread_radius=1, blur_radius=2, offset=ft.Offset(0,0), color=ft.colors.BLUE_GREY_100,),
            ),
        ft.Container(
            ft.Row(
                controls=[
                    txt_serial_no,
                    # txt_series_name,
                    txt_car_name,
                    txt_cata_no,
                    txt_genre,
                    txt_country,
                    txt_scale,
                ],
                alignment="center",
            ),
            
        ),
        ft.Row(
            controls=[
                suggestions,
                ft.ElevatedButton(text="登録", on_click=append_latest_value, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0),
                # ft.ElevatedButton(text="シリーズ名継承", on_click=inheritance_series, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0),
                ft.ElevatedButton(text="初特", on_click=set_shotoku, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0),
                ft.ElevatedButton(text="クリア", on_click=clear_form, bgcolor=ft.colors.PINK_50, on_hover=on_hover_pink, color=ft.colors.PINK, opacity=1.0),
                ],
            alignment="end",  # 右寄せ
            expand=True,
        ),
    )

ft.app(main)