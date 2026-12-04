import flet as ft


def main(page: ft.Page):


    # Imageコントロール
    # page.add(ft.Image(src="ball.png",expand=True))

    output_folder = ft.Ref[ft.Text]()

    page.theme_mode = ft.ThemeMode.LIGHT
    page.padding = 50
    page.update()

    def on_folder_picked(e: ft.FilePickerResultEvent):
        if e.path:
            output_folder.current.value = e.path
            page.update()

    folder_picker = ft.FilePicker(on_result=on_folder_picked)

    def show_pick_folder(_: ft.ControlEvent):
        folder_picker.get_directory_path()

    folder_picker_btn = ft.Row(controls=[
        ft.ElevatedButton("Select Output Folder", on_click=show_pick_folder),
        ft.Text(ref=output_folder)
    ])

    img0 = ft.Image(
        src=f"C:\\Users\\tana9\\Pictures\\_temp\\te\\DSC03113.JPG",
        width=100,
        fit=ft.ImageFit.CONTAIN,
    )

    page.title = "Anamorphic Resizer"
    page.window_width = 1200  # 幅
    page.window_height = 520  # 高さ
    # page.window_top = 100  # 位置(TOP)
    # page.window_left = 240  # 位置(LEFT)
    page.add(img0,folder_picker_btn)

ft.app(target=main)