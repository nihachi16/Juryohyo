import flet as ft
import openpyxl
import re
import threading
import openpyxl.styles
from openpyxl.styles import Alignment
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

def get_latest_values(sheet, row_latest_num, num_rows=30):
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
    wb = openpyxl.load_workbook('重量表_3.1.1.xlsx', read_only=True)
    sheet = wb['登録一覧']
    print("loading table..")
    row_latest_num = find_latest_non_empty_row(sheet,'B')
    print("latest row found")
    latest_values = get_latest_values(sheet, row_latest_num)
    print("latest 5 rows retrieved")
    wb.close()
    return latest_values

# def add_new_row(write_data):
#     meiryo_font = openpyxl.styles.Font(name='メイリオ')
#     wb = openpyxl.load_workbook('重量表_3.1.0.xlsx', read_only=False)
#     sheet = wb['登録一覧']
#     search_serial = write_data[-1][0]
#     print("write data is")
#     print(write_data[-1])
#     print("serch this num.")
#     print(search_serial)
#     found = False
#     start_row = int(write_data[0][0])-10
#     print("start_row")
#     print(start_row)
#     for row in sheet.iter_rows(min_row=start_row,max_row=start_row+80, min_col=1, max_col=1):
#         cell = row[0]
#         # print(row)
#         if isinstance(cell.value, int) and cell.value == int(search_serial):
#             row_write_num = cell.row
#             print("found")
#             print(row_write_num)
#             found = True
#             break
#     if not found:
#         row_write_num = find_latest_non_empty_row(sheet, 'B')
#         print("not found")
#         print(row_write_num)
#     for r in range(len(write_data)):
#         for i, value in enumerate(write_data[r]):
#             cell = sheet.cell(row=row_write_num, column=i+1)
#             cell.value = value
#             cell.font = meiryo_font
#     sheet.cell(row=row_write_num,column=1).alignment = Alignment(horizontal='right')
#     print("new row appended")
#     wb.save('重量表_3.1.0.xlsx')
#     print("file saved")
    
#     wb.close()

def containar_text(text, width):
    return ft.Container(content=ft.Text(text), alignment=ft.alignment.center, width=width, margin=-10, padding=-20)

def containar_text_left(text, width):
    return ft.Container(content=ft.Text(text), alignment=ft.alignment.center_left, width=width, margin=-10, padding=-20)



def create_suggest(num_rows=500):
    global past_row_no
    past_row_no = 0
    wb = openpyxl.load_workbook('重量表_3.1.1.xlsx', read_only=False)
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
    
    def clear_notification():
        info_txt.value = ""
        page.update()

    def show_notification(message):
        info_txt.value = message
        page.update()
        # 20秒後に通知を消す
        threading.Timer(20, clear_notification).start()
    
    def on_edit_click(e):
      global past_row_no
      past_row_no = 0
      row_data = e.control.data
      print(row_data)
      global edit_row_no
      edit_row_no = int(row_data[0])
      txt_serial_no.value = row_data[0]
      txt_car_name.value = row_data[1]
      txt_cata_no.value = row_data[2]
      txt_genre.value = row_data[3]
      txt_country.value = row_data[4]
      txt_scale.value = row_data[5]
      txt_car_name.focus()
      page.update()

    def container_button(data, width):
      return ft.Container(content=ft.IconButton(icon=ft.icons.EDIT, on_click=on_edit_click, data=data, width=width))
    
    # Excelシートに追加
    def add_new_row(write_data):
      meiryo_font = openpyxl.styles.Font(name='メイリオ')
      wb = openpyxl.load_workbook('重量表_3.1.1.xlsx', read_only=False)
      sheet = wb['登録一覧']
      search_serial = int(write_data[0]) - 1
      print("write data is:")
      print(write_data)
      # print("serch this num.")
      # print(search_serial)
      found = False
      start_row = int(write_data[0])-10
      # print("start_row")
      # print(start_row)
      for row in sheet.iter_rows(min_row=start_row,max_row=start_row+80, min_col=1, max_col=1):
          cell = row[0]
          # print(row)
          if isinstance(cell.value, int) and cell.value == int(search_serial):
              row_write_num = int(cell.row) + 1
              # print("write_data was found in past row")
              # print(row_write_num)
              found = True
              break
          elif isinstance(cell.value, str) and cell.value == str(search_serial):
              row_write_num = int(cell.row) + 1
              # print("write_data was found in past row")
              # print(row_write_num)
              found = True
              break
      if not found:
          row_write_num = find_latest_non_empty_row(sheet, 'B')
          print("not found")
          print(row_write_num)
      for i, value in enumerate(write_data):
          cell = sheet.cell(row=row_write_num, column=i+1)
          cell.value = value
          cell.font = meiryo_font
      sheet.cell(row=row_write_num,column=1).alignment = Alignment(horizontal='right')
      print("new row appended")
      global latest_values
      try:
        wb.save('重量表_3.1.1.xlsx')
        print("file saved")
        latest_values = load_last_5rows()
        return True
      except PermissionError:
        print("Close the Excel file")
        suggestions.controls.clear()
        show_notification("登録できませんでした。プログラムとExcelファイルを閉じて再試行してください。")
        latest_values = load_last_5rows()
        return False
      
      # print("latest_values")
      # print(latest_values)
      # global past_row_no
      # past_row_no = 0
      # write_data = latest_values[5:]
      # txt_serial_no.value = int(latest_values[-1][0])+1
      # txt_car_name.value=txt_cata_no.value=txt_genre.value=txt_scale.value = ""
      # txt_country.value = "V"
      # latest_table.update()
      # print("table update done")
      page.update()
      wb.close()
    
    global latest_values
    latest_values = load_last_5rows()
    
    width_0 = 20
    width_1 = 640
    width_2 = 52
    width_3 = 52
    width_4 = 40
    
    latest_table = ft.DataTable(
        width=1160,
        
        columns=[
            ft.DataColumn(containar_text("通番",width_0)),
            ft.DataColumn(containar_text("車名",width_1)),
            ft.DataColumn(containar_text("カタログ番号",width_2)),
            ft.DataColumn(containar_text("分類",width_3)),
            ft.DataColumn(containar_text("製造国",width_3)),
            ft.DataColumn(containar_text("スケール",width_3)),
            ft.DataColumn(containar_text("編集",width_4)),
            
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
                    ft.DataCell(container_button(latest_values[-5],width_4)),
                ],
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-4][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-4][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-4][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-4][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-4][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-4][5],width_3)),
                    ft.DataCell(container_button(latest_values[-4],width_4)),
                ],
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-3][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-3][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-3][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-3][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-3][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-3][5],width_3)),
                    ft.DataCell(container_button(latest_values[-3],width_4)),
                ],
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-2][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-2][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-2][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-2][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-2][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-2][5],width_3)),
                    ft.DataCell(container_button(latest_values[-2],width_4)),
                ],
            ),
            ft.DataRow(
                cells=[
                    ft.DataCell(containar_text(latest_values[-1][0],width_0)),
                    ft.DataCell(containar_text_left(latest_values[-1][1],width_1)),
                    ft.DataCell(containar_text(latest_values[-1][2],width_2)),
                    ft.DataCell(containar_text(latest_values[-1][3],width_3)),
                    ft.DataCell(containar_text(latest_values[-1][4],width_3)),
                    ft.DataCell(containar_text(latest_values[-1][5],width_3)),
                    ft.DataCell(container_button(latest_values[-1],width_4)),
                ],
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
            if past_row_no > -30:
                past_row_no -= 1
            else:
                past_row_no = -30
            txt_car_name.value = latest_values[past_row_no][1]
            txt_cata_no.value = latest_values[past_row_no][2]
            txt_genre.value = latest_values[past_row_no][3]
            txt_country.value = latest_values[past_row_no][4]
            txt_scale.value = latest_values[past_row_no][5]
        elif e.key == "Arrow Down":
            if past_row_no < 29:
                past_row_no += 1
            else:
                past_row_no = 29
            txt_car_name.value = latest_values[past_row_no][1]
            txt_cata_no.value = latest_values[past_row_no][2]
            txt_genre.value = latest_values[past_row_no][3]
            txt_country.value = latest_values[past_row_no][4]
            txt_scale.value = latest_values[past_row_no][5]
        # elif e.key == "Tab":
        #     if page.focused == txt_car_name:
        #         txt_cata_no.focus()
        #     elif page.focused == txt_cata_no:
        #         txt_genre.focus()
        #     elif page.focused == txt_genre:
        #         txt_country.focus()
        #     elif page.focused == txt_country:
        #         txt_scale.focus()
        #     elif page.focused == txt_scale:
        #         btn_append.focus()
        #     elif page.focused == btn_append:
        #         btn_append_w.focus()

        # print(past_row_no)
        page.update()

    def remove_spaces(input_string):
        return input_string.replace(" ", "")
    
    def find_index(latest_values, value):
        return next((index for index, sublist in enumerate(latest_values) if int(sublist[0]) == value), -1)

    def delete_spaces(car_name):
        # 先頭と末尾の半角スペースを削除
        car_name = car_name.strip()
    
        # 連続する半角スペースを単一の半角スペースに置き換え
        car_name = ' '.join(car_name.split())
        
        return car_name

    # dropdown初期値
    global current_value
    current_value = 1
    
    def append_latest_value(e):
        global latest_values
        global past_row_no
        global assist
        assist = 0
        past_row_no = 0
        suggestions.controls.clear()
        # car_name = str(txt_series_name.value) + " " + str(txt_car_name.value)
        car_name = str(txt_car_name.value)
        car_name = delete_spaces(car_name)
        write_data = [txt_serial_no.value,car_name,txt_cata_no.value,txt_genre.value,txt_country.value,txt_scale.value]
        car_name_check = remove_spaces(write_data[1])
        if car_name_check != "":
            # print(write_data)
            # print("txt_serial_no.value")
            # print(txt_serial_no.value)
            # print("latest_values[-1][0]")
            # print(latest_values[-1][0])
            if int(txt_serial_no.value) > int(latest_values[-1][0]):
                latest_values.append(write_data)
                new_row = [ft.DataRow(
                        cells=[
                            ft.DataCell(containar_text(write_data[0],width_0)),
                            ft.DataCell(containar_text_left(write_data[1],width_1)),
                            ft.DataCell(containar_text(write_data[2],width_2)),
                            ft.DataCell(containar_text(write_data[3],width_3)),
                            ft.DataCell(containar_text(write_data[4],width_3)),
                            ft.DataCell(containar_text(write_data[5],width_3)),
                            ft.DataCell(container_button(write_data,width_4)),
                        ]
                    )]
                latest_table.rows.extend(new_row)
                latest_table.rows.pop(0)
                                
            elif int(txt_serial_no.value) <= int(latest_values[-1][0]):
                print("replace data")
                replace_row_num = int(find_index(latest_values, int(txt_serial_no.value)))
                print("latest_values[replace_row_num]")
                print(latest_values[replace_row_num])
                latest_values[replace_row_num] = write_data
                print("latest_values[replace_row_num] after")
                print(latest_values[replace_row_num])
                print("replace_row_num")
                print(replace_row_num)
                table_row_replace_num = replace_row_num - 25
                print("table_row_replace_num")
                print(table_row_replace_num)
                new_row = ft.DataRow(
                        cells=[
                            ft.DataCell(containar_text(write_data[0],width_0)),
                            ft.DataCell(containar_text_left(write_data[1],width_1)),
                            ft.DataCell(containar_text(write_data[2],width_2)),
                            ft.DataCell(containar_text(write_data[3],width_3)),
                            ft.DataCell(containar_text(write_data[4],width_3)),
                            ft.DataCell(containar_text(write_data[5],width_3)),
                            ft.DataCell(container_button(write_data,width_4)),
                        ]
                    )
                latest_table.rows[table_row_replace_num] = new_row
                            
            # latest_table.rows.extend(new_row)
            # latest_table.rows.pop(0)
            latest_table.update()
            page.update()
            append_main_table(write_data,0)
        else:
            txt_car_name.focus()
            page.update()
            print("no value")

    def append_latest_value_with_header(e):
        global latest_values
        global past_row_no
        global current_value
        global assist
        assist = 0
        
        suggestions.controls.clear()
        past_row_no = 0
        # car_name = str(txt_series_name.value) + " " + str(txt_car_name.value)
        if txt_car_name.value == "":
          txt_car_name.focus()
          page.update()
          print("no value")
          return 0

        car_name = str(txt_header.value) + " " + str(text_field_n.value) + " " + str(txt_car_name.value)
        car_name = delete_spaces(car_name)
        write_data = [txt_serial_no.value,car_name,txt_cata_no.value,txt_genre.value,txt_country.value,txt_scale.value]
        car_name_check = remove_spaces(write_data[1])
        if car_name_check != "":
            # print(write_data)
            # print("txt_serial_no.value")
            # print(txt_serial_no.value)
            # print("latest_values[-1][0]")
            # print(latest_values[-1][0])
            if int(txt_serial_no.value) > int(latest_values[-1][0]):
                latest_values.append(write_data)
                new_row = [ft.DataRow(
                        cells=[
                            ft.DataCell(containar_text(write_data[0],width_0)),
                            ft.DataCell(containar_text_left(write_data[1],width_1)),
                            ft.DataCell(containar_text(write_data[2],width_2)),
                            ft.DataCell(containar_text(write_data[3],width_3)),
                            ft.DataCell(containar_text(write_data[4],width_3)),
                            ft.DataCell(containar_text(write_data[5],width_3)),
                            ft.DataCell(container_button(write_data,width_4)),
                        ]
                    )]
                latest_table.rows.extend(new_row)
                latest_table.rows.pop(0)
                                
            elif int(txt_serial_no.value) <= int(latest_values[-1][0]):
                print("replace data")
                replace_row_num = int(find_index(latest_values, int(txt_serial_no.value)))
                print("latest_values[replace_row_num]")
                print(latest_values[replace_row_num])
                latest_values[replace_row_num] = write_data
                print("latest_values[replace_row_num] after")
                print(latest_values[replace_row_num])
                print("replace_row_num")
                print(replace_row_num)
                table_row_replace_num = replace_row_num - 25
                print("table_row_replace_num")
                print(table_row_replace_num)
                new_row = ft.DataRow(
                        cells=[
                            ft.DataCell(containar_text(write_data[0],width_0)),
                            ft.DataCell(containar_text_left(write_data[1],width_1)),
                            ft.DataCell(containar_text(write_data[2],width_2)),
                            ft.DataCell(containar_text(write_data[3],width_3)),
                            ft.DataCell(containar_text(write_data[4],width_3)),
                            ft.DataCell(containar_text(write_data[5],width_3)),
                            ft.DataCell(container_button(write_data,width_4)),
                        ]
                    )
                latest_table.rows[table_row_replace_num] = new_row
                            
            # latest_table.rows.extend(new_row)
            # latest_table.rows.pop(0)
            latest_table.update()
            page.update()
            append_main_table(write_data,1)
            current_value += 1
            update_text_field()
        else:
            txt_car_name.focus()
            page.update()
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
        maker_value = f"{txt_header.value} {txt_car_name.value}"

        if "トミカリミテッドヴィンテージNEO" in maker_value:
            txt_cata_no.value = "LV-N"
            txt_genre.value = "TLVN"
            txt_country.value = ""
            txt_scale.value = "64"
        elif "トミカリミテッドヴィンテージネオ" in maker_value and "NEO" not in maker_value:
            if "ネオ" in txt_header.value:
              value_temp = txt_header.value
              txt_header.value = value_temp.replace("ヴィンテージネオ", "ヴィンテージNEO")
            elif "ネオ" in txt_car_name.value:
              value_temp = txt_car_name.value
              txt_car_name.value = value_temp.replace("ヴィンテージネオ", "ヴィンテージNEO")
            
            txt_cata_no.value = "LV-N"
            txt_genre.value = "TLVN"
            txt_country.value = ""
            txt_scale.value = "64"
        elif "トミカリミテッドヴィンテージ" in maker_value and "ネオ" not in maker_value:
            txt_cata_no.value = "LV-"
            txt_genre.value = "TLV"
            txt_country.value = ""
            txt_scale.value = "64"
        elif "トミカリミテッド" in maker_value and "ヴィンテージ" not in maker_value:
            txt_genre.value = "TL"
            txt_country.value = ""
        elif "AEON" in maker_value:
            txt_genre.value = "AEON"
        elif "アピタ" in maker_value:
            txt_genre.value = "アピタ"
        elif "トイザらス" in maker_value:
            txt_genre.value = "トイザ"
        elif "ヤマダ電機" in maker_value:
            txt_genre.value = "YAMADA"
        elif "エディオン" in maker_value:
            txt_genre.value = "EDION"
        elif "ジョーシン" in maker_value:
            txt_genre.value = "Joshin"
        elif "イトーヨーカドー" in maker_value:
            txt_genre.value = "イトヨ"
        elif "株主" in maker_value:
            txt_genre.value = "優待"
        elif "REBORN" in maker_value:
            txt_genre.value = "REBORN"
        elif "外国車シリーズ" in maker_value:
            txt_cata_no.value = "F"
            txt_genre.value = "青箱"
            txt_country.value = "J"
        elif "トミカプレミアム" in maker_value:
            txt_genre.value = "PREMIUM"
        elif "custom works" in maker_value:
            txt_genre.value = "CW"
            txt_country.value = "C"
        elif "ジブリ" in maker_value:
            txt_genre.value = "ジブリ"
        elif "ディズニー" in maker_value:
            txt_genre.value = "Disney"
        elif "標識セット" in maker_value:
            txt_genre.value = "A.R.T.S"
        elif "トミカショップ" in maker_value:
            txt_genre.value = "TS"
        elif "入場記念" in maker_value:
            txt_genre.value = "入"
        elif "トミカ博" in maker_value:
            txt_genre.value = "ト博"
        elif "トミカイベントモデル" in maker_value:
            txt_genre.value = "TEM"
        elif "組み立て" in maker_value:
            txt_genre.value = "組立"
        elif "Disney Vehicle Collection" in maker_value:
            txt_genre.value = "TDR"
        elif "東京モーターショー" in maker_value:
            txt_genre.value = "東モ"
        elif txt_genre.value == "ロング":
            try:
                if int(txt_cata_no.value) < 121:
                    txt_genre.value = ""
            except ValueError:
                pass
        else:
            pass
        page.update()

    

    def append_main_table(write_data_in,gnr):
        global latest_values
        global past_row_no
        past_row_no = 0
        write_data = write_data_in
        txt_serial_no.value = int(latest_values[-1][0])+1
        txt_car_name.value=txt_cata_no.value=txt_scale.value = ""
        txt_country.value = "V"
        if gnr == 1:
          txt_genre.value = latest_values[-1][3]
        elif gnr == 0:
          txt_genre.value = ""
        # print(write_data)
        add_new_row(write_data)
        print("append prosess done")
        txt_car_name.focus()
        page.update()

    def clear_up_form(e):
        global past_row_no
        global current_value
        global assist
        assist = 0
        past_row_no = 0
        txt_serial_no.value = int(latest_values[-1][0])+1
        txt_car_name.value=txt_cata_no.value=txt_genre.value=txt_scale.value = ""
        txt_country.value = "V"
        print("form cleared")
        suggestions.controls.clear()
        txt_car_name.focus()
        page.update()

    def clear_btm_form(e):
        global past_row_no
        global current_value
        global assist
        assist = 0
        past_row_no = 0
        txt_serial_no.value = int(latest_values[-1][0])+1
        txt_car_name.value=txt_cata_no.value=txt_genre.value=txt_scale.value = ""
        txt_country.value = "V"
        txt_header.value = ""
        text_field_n.value = ""
        dropdown.value = ""
        dropdown.update()
        current_value = 1
        print("form cleared")
        text_field_n.visible = False
        add_button.visible = False
        subtract_button.visible = False
        suggestions.controls.clear()
        txt_car_name.focus()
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
        global latest_values
        txt_car_name.value = latest_values[-1][1]
        txt_cata_no.value = latest_values[-1][2]
        txt_genre.value = "初特"
        txt_country.value = latest_values[-1][4]
        txt_scale.value = latest_values[-1][5]
        txt_car_name.focus()
        page.update()

    global assist
    assist = 0


    def txt_car_name_changed(e):
        global past_row_no
        global assist
        
        past_row_no = 0
        query = e.control.value

        if query == "":
           assist = 0

        suggestions.controls.clear()

        if query:
            if query.endswith(" "):
              # 末尾の半角スペースを削除
              query = e.control.value.strip()
              # スペースで区切られた単語のリストを取得
              query_words = query.split(' ')
              last_word = query_words[-1].lower()
              if query_words[-1] == "TL" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("TL ", "") + "トミカリミテッド "
                assist = 2
              elif query_words[-1] == "TLV" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("TLV ", "") + "トミカリミテッドヴィンテージ "
                assist = 2
              elif query_words[-1] == "TLVN" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("TLVN ", "") + "トミカリミテッドヴィンテージNEO "
                assist = 2
              elif query_words[-1] == "P" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("P ", "") + "トミカプレミアム "
                assist = 2
              elif query_words[-1] == "TP" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("TP ", "") + "トミカプレミアム "
                assist = 2
              elif query_words[-1] == "TPR" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("TPR ", "") + "トミカプレミアム Racing "
                assist = 2
              elif query_words[-1] == "TPU" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("TPU ", "") + "トミカプレミアム Unlimited "
                assist = 2
              elif query_words[-1] == "TCW" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("TCW ", "") + "tomica custom works "
                assist = 2
              elif query_words[-1] == "REB" and assist<2:
                txt_car_name.value = txt_car_name.value.replace("REB ", "") + "トミカ REBORN "
                assist = 2

            # 末尾の半角スペースを削除
            query = e.control.value.strip()

            # スペースで区切られた単語のリストを取得
            query_words = query.split(' ')
            last_word = query_words[-1].lower()

            if query_words[-1] == "TCN" and assist<1:
              txt_car_name.value = txt_car_name.value + "オリジナル "
              assist = 1
            elif query_words[-1] == "AEON" and assist<1:
              txt_car_name.value = txt_car_name.value + " No."
              assist = 1
            elif query_words[-1] == "TS" and assist<1:
              txt_car_name.value = "トミカショップオリジナル "
              assist = 1
            elif query_words[-1] == "TEM" and assist<1:
              txt_car_name.value = "トミカイベントモデル "
              assist = 1
            elif query_words[-1] == "TTM" and assist<1:
              txt_car_name.value = "タカラトミーモール "
              assist = 1
            elif query_words[-1] == "EDION" and assist<1:
              txt_car_name.value = "エディオンオリジナル "
              assist = 1
            elif query_words[-1] == "Joshin" and assist<1:
              txt_car_name.value = "ジョーシンオリジナル "
              assist = 1
            elif query_words[-1] == "TDP" and assist<1:
              txt_car_name.value = "トイズドリームプロジェクト "
              assist = 1
            elif query_words[-1] == "JMS" and assist<1:
              txt_car_name.value = txt_car_name.value.replace("JMS", "") + "ジャパンモビリティショー開催記念トミカ "
              assist = 1
            elif query_words[-1] == "TMS" and assist<1:
              txt_car_name.value = txt_car_name.value.replace("TMS", "") + "東京モーターショー開催記念トミカ "
              assist = 1
            elif query_words[-1] == "Veh" and assist<2:
              txt_car_name.value = txt_car_name.value + "icle "
              assist = 2
            elif query_words[-1] == "Colle" and assist<2:
              txt_car_name.value = txt_car_name.value + "ction "
              assist = 2
            elif query_words[-1] == "Ho" and assist<3:
              txt_car_name.value = txt_car_name.value + "nda "
              assist = 3
            elif query_words[-1] == "LE" and assist<3:
              txt_car_name.value = txt_car_name.value + "XUS "
              assist = 3
            elif query_words[-1] == "SU" and assist<3:
              txt_car_name.value = txt_car_name.value + "BARU "
              assist = 3
            elif query_words[-1] == "UD" and assist<3:
              txt_car_name.value = txt_car_name.value + "トラックス "
              assist = 3
            elif query_words[-1] == "Lam" and assist<3:
              txt_car_name.value = txt_car_name.value + "borghini "
              assist = 3
            elif query_words[-1] == "Fer" and assist<3:
              txt_car_name.value = txt_car_name.value + "rari "
              assist = 3
            elif query_words[-1] == "Mer" and assist<3:
              txt_car_name.value = txt_car_name.value + "cedes-Benz "
              assist = 3
            elif query_words[-1] == "CHE" and assist<3:
              txt_car_name.value = txt_car_name.value + "VROLET "
              assist = 3
            elif query_words[-1] == "AST" and assist<3:
              txt_car_name.value = txt_car_name.value + "ON MARTIN "
              assist = 3
            elif query_words[-1] == "TES" and assist<3:
              txt_car_name.value = txt_car_name.value + "LA "
              assist = 3
            elif query_words[-1] == "Boe" and assist<3:
              txt_car_name.value = txt_car_name.value + "ing "
              assist = 3
            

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

    def hyoshiki_no():
      # Excelファイルを読み取り専用で開く
      workbook = openpyxl.load_workbook("重量表_3.1.1.xlsx", read_only=True)      
      # "登録一覧"シートを対象とする
      sheet = workbook["登録一覧"]      
      # B列のデータを取得
      data = []
      for row in sheet.iter_rows(min_col=2, max_col=2, values_only=True):
          if row[0] is not None:
              data.append(row[0])
      
      # データのある最も下端の行から検索
      data.reverse()      
      # "標識セット"が含まれる文字列を検索し、10個分をリストに格納
      found_strings = []
      for value in data:
          if "標識セット" in value:
              found_strings.append(value)
              if len(found_strings) == 10:
                  break
      
      # "標識セット"に続く整数を抽出
      numbers = []
      for string in found_strings:
          match = re.search(r"標識セット(\d{1,2})", string)
          if match:
              numbers.append(int(match.group(1)))
      
      # 最大値を求める
      max_value = max(numbers)      
      # 最大値の数をカウント
      max_count = numbers.count(max_value)      
      # 条件に応じて値を返す
      if max_count < 3:
          return max_value
      else:
          return int(max_value + 1)

    def txt_header_changed(e):
      global assist
      query = txt_header.value
      if query == "":
         assist = 0
      if query.endswith(" "):
        # 末尾の半角スペースを削除
        query = e.control.value.strip()
        # スペースで区切られた単語のリストを取得
        query_words = query.split(' ')
        last_word = query_words[-1].lower()
        if query_words[-1] == "TL" and assist<2:
          txt_header.value = txt_header.value.replace("TL ", "") + "トミカリミテッド "
          assist = 2
        elif query_words[-1] == "TLV" and assist<2:
          txt_header.value = txt_header.value.replace("TLV ", "") + "トミカリミテッドヴィンテージ "
          assist = 2
        elif query_words[-1] == "TLVN" and assist<2:
          txt_header.value = txt_header.value.replace("TLVN ", "") + "トミカリミテッドヴィンテージNEO "
          assist = 2
        elif query_words[-1] == "P" and assist<2:
          txt_header.value = txt_header.value.replace("P ", "") + "トミカプレミアム "
          assist = 2
        elif query_words[-1] == "TP" and assist<2:
          txt_header.value = txt_header.value.replace("TP ", "") + "トミカプレミアム "
          assist = 2
        elif query_words[-1] == "TPR" and assist<2:
          txt_header.value = txt_header.value.replace("TPR ", "") + "トミカプレミアム Racing "
          assist = 2
        elif query_words[-1] == "TPU" and assist<2:
          txt_header.value = txt_header.value.replace("TPU ", "") + "トミカプレミアム Unlimited "
          assist = 2
        elif query_words[-1] == "TTM" and assist<1:
          txt_header.value = "タカラトミーモール "
          assist = 1
        elif query_words[-1] == "JMS" and assist<1:
          txt_header.value = txt_header.value.replace("JMS", "") + "ジャパンモビリティショー "
          assist = 1
        elif query_words[-1] == "TMS" and assist<1:
          txt_header.value = txt_header.value.replace("TMS", "") + "東京モーターショー開催記念トミカ "
          assist = 1

      query = txt_header.value.strip()
      query_words = query.split(' ')
      last_word = query_words[-1]
      if last_word == "優待" and assist == 0 and len(query_words) < 3:
        print(query_words[0] + " 株主優待限定企画セット ")
        # txt_header.value = ""
        txt_header.value = query_words[0] + " 株主優待限定企画セット "
        txt_genre.value = "優待"
        txt_car_name.focus()
        assist = 1
      elif last_word == "エディオン" and assist == 0 and len(query_words) < 2:
        txt_header.value = query_words[0] + " オリジナル "
        txt_genre.value = "EDION"
        txt_car_name.focus()
        assist = 1
      elif last_word == "トイザらス" and assist == 0 and len(query_words) < 2:
        txt_header.value = query_words[0] + "オリジナル "
        txt_genre.value = "トイザ"
        txt_car_name.focus()
        assist = 1
      elif last_word == "ジャパンモビリティショー" and assist < 2 and len(query_words) < 4:
        txt_header.value = query_words[0].replace("ジャパンモビリティショー", "") + " ジャパンモビリティショー開催記念トミカ "
        dropdown.value = "No.n"
        dropdown.update()
        txt_genre.value = "JMS"
        update_text_field()
        txt_car_name.focus()
        assist = 1
      elif "標識" in last_word and assist == 0:
        hyoshiki_num = hyoshiki_no()
        txt_header.value = "トミカ 標識セット" + str(hyoshiki_num)
        dropdown.value = "ⓝ"
        txt_genre.value = "A.R.T.S"
        dropdown.update()
        update_text_field()
        txt_car_name.focus()
        assist = 1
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
        txt_car_name.focus()
        page.update()

    def fill_genre_by_no(e):
        try:
            if int(txt_cata_no.value) >= 120:
                txt_genre.value = "ロング"
        except ValueError:
            pass
        page.update()

    def on_hover_cyan(e):
        e.control.bgcolor = ft.colors.CYAN_100 if e.data == "true" else ft.colors.CYAN_50
        e.control.update()

    def on_hover_pink(e):
        e.control.bgcolor = ft.colors.PINK_100 if e.data == "true" else ft.colors.PINK_50
        e.control.update()
    

    # print(latest_values)
    txt_serial_no = ft.TextField(label="通番", value=int(latest_values[-1][0])+1, border=ft.InputBorder.UNDERLINE, width=45, text_align=ft.TextAlign.CENTER, read_only=True)
    # txt_series_name = ft.TextField(label="シリーズ名", border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.LEFT, width=285)
    txt_car_name = ft.TextField(label="メーカ、車名", on_change=txt_car_name_changed, border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.LEFT, width=695)
    txt_cata_no = ft.TextField(label="カタログ番号", on_focus=on_classification_focus, on_change=fill_genre_by_no, border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    txt_genre = ft.TextField(label="分類", on_change=on_classification_input, border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    txt_country = ft.TextField(value="V", label="製造国", border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    txt_scale = ft.TextField(label="スケール", border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.CENTER, width=90)
    suggestions = ft.Column()
    txt_header = ft.TextField(label="セット、シリーズ名", on_change=txt_header_changed, border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.LEFT, width=400)
    info_txt = ft.Text()

    btn_append = ft.ElevatedButton(text="登録", on_click=append_latest_value, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0)
    # ft.ElevatedButton(text="シリーズ名継承", on_click=inheritance_series, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0),
    btn_shotoku = ft.ElevatedButton(text="初特", on_click=set_shotoku, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0)
    # ft.ElevatedButton(text="頭付登録", on_click=append_latest_value_with_header, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0),
    btn_clear_upper = ft.ElevatedButton(text="上段初期化", on_click=clear_up_form, bgcolor=ft.colors.PINK_50, on_hover=on_hover_pink, color=ft.colors.PINK, opacity=1.0, width=120)

    btn_append_w = ft.ElevatedButton(text="接頭付登録", on_click=append_latest_value_with_header, bgcolor=ft.colors.CYAN_50, on_hover=on_hover_cyan, color=ft.colors.CYAN_600, opacity=1.0, )
    btn_clear_all = ft.ElevatedButton(text="全初期化", on_click=clear_btm_form, bgcolor=ft.colors.PINK_50, on_hover=on_hover_pink, color=ft.colors.PINK, opacity=1.0, width=120)

    # 丸囲み数字のリストを作成
    circled_numbers = [chr(i) for i in range(0x2460, 0x2474)]
     # プルダウンの選択肢
    options = [" ", "ⓝ", "(n)", "No.n", "第n弾"]
    
    

    def update_text_field():
        if dropdown.value == " ":
            text_field_n.visible = False
            add_button.visible = False
            subtract_button.visible = False
            text_field_n.value = ""
        elif dropdown.value == "ⓝ":
            text_field_n.visible = True
            add_button.visible = True
            subtract_button.visible = True
            if 1 <= current_value <= 20:
                text_field_n.value = circled_numbers[current_value - 1]
            else:
                text_field_n.value = str(current_value)
        elif dropdown.value == "(n)":
            text_field_n.visible = True
            add_button.visible = True
            subtract_button.visible = True
            text_field_n.value = f"({current_value})"
        elif dropdown.value == "No.n":
            text_field_n.visible = True
            add_button.visible = True
            subtract_button.visible = True
            text_field_n.value = f"No.{current_value}"
        elif dropdown.value == "第n弾":
            text_field_n.visible = True
            add_button.visible = True
            subtract_button.visible = True
            text_field_n.value = f"第{current_value}弾"
        text_field_n.update()
        page.update()

    def on_dropdown_change(e):
        global current_value
        current_value = 1
        update_text_field()

    def on_add_click(e):
        global current_value
        if dropdown.value != " " and current_value < 120:
            current_value += 1
            update_text_field()

    def on_subtract_click(e):
        global current_value
        if dropdown.value != " " and current_value > 1:
            current_value -= 1
            update_text_field()

    
    # プルダウンメニュー
    dropdown = ft.Dropdown(
        options=[ft.dropdown.Option(option) for option in options],
        label=" ",
        value=" ",
        on_change=on_dropdown_change,
        border=ft.InputBorder.UNDERLINE,
        width=100
    )

    # テキストフィールド
    text_field_n = ft.TextField(label=" ", border=ft.InputBorder.UNDERLINE, text_align=ft.TextAlign.LEFT,width=50, visible=False)

    # 加算ボタン
    add_button = ft.IconButton(
        icon=ft.icons.ADD,
        on_click=on_add_click,
        width=40,
        visible=False
    )

    # 減算ボタン
    subtract_button = ft.IconButton(
        icon=ft.icons.REMOVE,
        on_click=on_subtract_click,
        width=40,
        visible=False
    )
    

    
    

    upleft_items = ft.Row(
        controls=[
            txt_header,
            dropdown,
            text_field_n,
            add_button,
            subtract_button
        ],
        alignment="start",
    )

    downleft_items = ft.Row(
        controls=[
            ft.Container(width=50),
            suggestions,
        ],
        alignment="start",
    )

    upright_items = ft.Row(
        controls=[
            btn_append,
            btn_shotoku,
            btn_clear_upper
        ],
        alignment=ft.Alignment(0, -1),
    )

    downright_items = ft. Row(
        controls=[
            btn_append_w,
            btn_clear_all,
        ],
        alignment=ft.Alignment(0, 1),
    )
    
    page.title = "新規登録@重量表 Ver.1.6"
    page.window_width = 1200  # 幅
    page.window_height = 560  # 高さ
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
                alignment="left",
            ),
        ),
        
        
        ft.Row(
            controls=[
                upleft_items,
                ft.Container(expand=True),
                upright_items,
            ],
            alignment="end",
            
        ),
      

        ft.Row(
            controls=[
                downleft_items,
                ft.Container(expand=True),  # 左右のアイテムの間にスペースを挿入
                downright_items,
                ],
            alignment="end",  # 右寄せ
            expand=True,
        ),

        info_txt


    )

ft.app(target=main)
