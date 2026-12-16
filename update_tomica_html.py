from pathlib import Path
from datetime import datetime
import json
import re
import shutil
import sys

from openpyxl import load_workbook


# ============================================================
# 設定
# このPythonスクリプトと同じフォルダに、次の2ファイルを置いてください。
#   重量表_3.1.1.xlsx
#   tomica_weight_list.html
# ============================================================
EXCEL_FILE = "重量表_3.1.1.xlsx"
SHEET_NAME = "登録一覧"
HTML_FILE = "index.html"

# HTML内でJSONを格納しているscript要素のID
JSON_SCRIPT_ID = "tomica-data"

# バックアップは常にこの1ファイルだけを保持します
BACKUP_FILE = HTML_FILE + ".bak"


def normalize_cell(value):
    """Excelのセル値をHTML用JSONの値に整える。空白だけのセルは空文字にする。"""
    if value is None:
        return ""

    # Excelの数値セルは、整数なら小数点なしの文字列にする。
    # 車名・カタログ番号・スケールなどの表記を不用意に数値化しないため、
    # JSONには基本的に文字列として格納する。
    if isinstance(value, float) and value.is_integer():
        value = int(value)

    text = str(value).strip()
    # 半角・全角スペースだけのセルも空欄扱い
    if not text or not text.replace("\u3000", "").strip():
        return ""
    return text


def read_excel_data(excel_path):
    # read_only=Trueでメモリ使用量を抑え、values_only=Trueでセルオブジェクトを作らず値だけ取得
    workbook = load_workbook(excel_path, data_only=True, read_only=True)

    try:
        if SHEET_NAME not in workbook.sheetnames:
            raise ValueError(f'Excelに「{SHEET_NAME}」シートがありません。')

        sheet = workbook[SHEET_NAME]

        # 先頭6列だけを読み込む（今回のExcelの構成に合わせる）
        rows = sheet.iter_rows(min_row=1, max_col=6, values_only=True)

        # 1行目を見出しとして読み込む
        header_row = next(rows, None)
        if header_row is None:
            raise ValueError("Excelに見出し行がありません。")

        headers = [normalize_cell(value) for value in header_row]
        header_positions = {name: index for index, name in enumerate(headers) if name}

        required_headers = ["台数", "車名", "カタログ番号", "分類", "製造国", "スケール"]
        missing = [name for name in required_headers if name not in header_positions]
        if missing:
            raise ValueError(
                "Excelの1行目に必要な見出しがありません: " + "、".join(missing)
            )

        # 現在のHTMLが使用しているキー名「連番」に、Excelの「台数」を対応させる
        key_mapping = [
            ("連番", "台数"),
            ("車名", "車名"),
            ("カタログ番号", "カタログ番号"),
            ("分類", "分類"),
            ("製造国", "製造国"),
            ("スケール", "スケール"),
        ]

        records = []
        car_name_index = header_positions["車名"]

        for row_values in rows:
            # 車名が空欄、または半角・全角スペースだけの行はHTMLに反映しない
            car_name = normalize_cell(
                row_values[car_name_index] if car_name_index < len(row_values) else None
            )
            if not car_name:
                continue

            record = {}
            for json_key, excel_header in key_mapping:
                col_index = header_positions[excel_header]
                raw_value = row_values[col_index] if col_index < len(row_values) else None
                record[json_key] = normalize_cell(raw_value)

            records.append(record)

        return records

    finally:
        workbook.close()


def replace_embedded_json(html_text, records):
    """指定IDのapplication/json script要素の中身だけを置換する。"""
    pattern = (
        r'(<script\b(?=[^>]*\bid\s*=\s*["\']'
        + re.escape(JSON_SCRIPT_ID)
        + r'["\'])(?=[^>]*\btype\s*=\s*["\']application/json["\'])[^>]*>)'
        r'.*?'
        r'(</script\s*>)'
    )

    json_text = json.dumps(records, ensure_ascii=False, indent=2)

    updated_html, count = re.subn(
        pattern,
        lambda match: match.group(1) + "\n  " + json_text + "\n  " + match.group(2),
        html_text,
        count=1,
        flags=re.IGNORECASE | re.DOTALL,
    )

    if count != 1:
        raise ValueError(
            f'HTML内に id="{JSON_SCRIPT_ID}" と '
            'type="application/json" を持つscript要素が見つかりません。'
        )

    return updated_html


def main():
    folder = Path(__file__).resolve().parent
    excel_path = folder / EXCEL_FILE
    html_path = folder / HTML_FILE
    backup_path = folder / BACKUP_FILE

    if not excel_path.is_file():
        raise FileNotFoundError(f"Excelファイルが見つかりません:\n{excel_path}")
    if not html_path.is_file():
        raise FileNotFoundError(f"HTMLファイルが見つかりません:\n{html_path}")

    print("Excelを読み込んでいます...")
    records = read_excel_data(excel_path)
    print(f"読み込み件数: {len(records)} 件")

    original_html = html_path.read_text(encoding="utf-8")
    updated_html = replace_embedded_json(original_html, records)

    # 更新前のHTMLを最新バックアップとして保存（既存の同名バックアップは上書き）
    shutil.copy2(html_path, backup_path)

    # 一時ファイル経由で書き込み、途中で失敗してHTMLが壊れる可能性を抑える
    temp_path = html_path.with_suffix(html_path.suffix + ".tmp")
    try:
        temp_path.write_text(updated_html, encoding="utf-8", newline="")
        temp_path.replace(html_path)
    except Exception:
        if temp_path.exists():
            temp_path.unlink()
        raise

    # 同じ用途の古い世代バックアップがあれば削除し、最新1つだけ残す
    for old_backup in folder.glob(HTML_FILE + ".bak.*"):
        try:
            old_backup.unlink()
        except OSError:
            pass

    print()
    print("HTMLを更新しました。")
    print(f"更新ファイル: {html_path.name}")
    print(f"バックアップ: {backup_path.name}")
    print(f"登録件数: {len(records)} 件")


if __name__ == "__main__":
    try:
        main()
    except Exception as error:
        print()
        print("エラーが発生したため、HTMLは更新されていません。")
        print(error)
        input("\nEnterキーを押すと終了します...")
        sys.exit(1)

    input("\nEnterキーを押すと終了します...")
