import os
import shutil
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

DATE_ROW_KEYS = [
    "daily_count_a",
    "daily_count_b",
    "daily_count_c",
]

LABEL_CELL_KEYS = [
    "label_count_a",
    "label_count_b",
    "label_count_c",
]

REPORT_KEYS = [
    "date_row_report",
    "label_report_a",
    "label_report_b",
]

DATE_ROW_COLUMN_MAP = {
    "daily_count_a": "B",
    "daily_count_b": "C",
    "daily_count_c": "D",
}


def input_report_datas() -> dict[str, int]:
    """日次で入力する件数を辞書にまとめる。"""
    report_datas = {
        "daily_count_a": int(input("日付行レポート用 件数Aを入力してください: ")),
        "daily_count_b": int(input("日付行レポート用 件数Bを入力してください: ")),
        "daily_count_c": int(input("日付行レポート用 件数Cを入力してください: ")),
        "label_count_a": int(input("項目名レポート用 件数Aを入力してください: ")),
        "label_count_b": int(input("項目名レポート用 件数Bを入力してください: ")),
        "label_count_c": int(input("項目名レポート用 件数Cを入力してください: ")),
    }
    return report_datas


def input_file_paths() -> dict[str, Path]:
    """ファイルのパスを入力する。"""
    file_paths = {
        "date_row_report": Path(input("日付行レポートのファイルパスを入力してください: ")),
        "label_report_a": Path(input("項目名レポートAのファイルパスを入力してください: ")),
        "label_report_b": Path(input("項目名レポートBのファイルパスを入力してください: ")),
    }
    return file_paths


def input_sheet_names() -> dict[str, str]:
    """シートの名前を入力する。"""
    sheet_names = {
        "date_row_report": input("日付行レポートのシート名を入力してください: "),
        "label_report_a": input("項目名レポートAのシート名を入力してください: "),
        "label_report_b": input("項目名レポートBのシート名を入力してください: "),
    }
    return sheet_names


def set_workbook_and_worksheet(
    file_paths: dict[str, Path],
    sheet_names: dict[str, str],
) -> dict[str, tuple]:
    """ワークブックとワークシートの辞書を作成する。"""
    workbooks_and_sheets = {}
    for key in REPORT_KEYS:
        wb = load_workbook(file_paths[key])
        ws = wb[sheet_names[key]]
        workbooks_and_sheets[key] = (wb, ws)
    return workbooks_and_sheets


def find_date_row(ws, target_date: date, date_column: str) -> int | None:
    """指定列から対象日と一致する行番号を探す。"""
    for row in range(1, ws.max_row + 1):
        cell_value = ws[f"{date_column}{row}"].value

        if hasattr(cell_value, "date"):
            cell_value = cell_value.date()

        if cell_value == target_date:
            return row
    return None


def write_values_to_date_row(
    ws,
    target_row: int,
    column_map: dict[str, str],
    report_datas: dict[str, int],
) -> None:
    """日付行に、項目名と列の対応表を使って値を書き込む。"""
    for item_name, column_name in column_map.items():
        ws[f"{column_name}{target_row}"] = report_datas[item_name]


def find_label_cell(ws, label_name: str):
    """シート全体から、指定した項目名が入っているセルを探す。"""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == label_name:
                return cell
    return None


def write_values_next_to_labels(ws, report_datas: dict[str, int]) -> None:
    """項目名セルを探し、その右隣のセルに値を書き込む。"""
    for item_name, value in report_datas.items():
        label_cell = find_label_cell(ws, item_name)
        if label_cell is None:
            print(f"項目 '{item_name}' が見つかりませんでした。")
            continue

        ws.cell(row=label_cell.row, column=label_cell.column + 1).value = value


def pick_report_datas(report_datas: dict[str, int], target_keys: list[str]) -> dict[str, int]:
    """指定したキーだけを取り出した辞書を作る。"""
    return {key: report_datas[key] for key in target_keys}


def backup_excel_files(file_paths: dict[str, Path]) -> None:
    """更新前のExcelファイルをbackupフォルダへコピーする。"""
    backup_folder = Path("backup") / datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_folder.mkdir(parents=True, exist_ok=True)

    for key, file_path in file_paths.items():
        backup_path = backup_folder / f"{key}_{file_path.name}"
        shutil.copy2(file_path, backup_path)
        print(f"{key}のバックアップを作成しました: {backup_path}")


def open_excel_files(file_paths: dict[str, Path]) -> None:
    """処理後のExcelファイルを確認用に開く。"""
    for key, file_path in file_paths.items():
        try:
            if os.name == "nt":
                os.startfile(file_path)
            elif os.name == "posix":
                os.system(f'open "{file_path}"')
            print(f"{key}を開きました: {file_path}")
        except Exception as error:
            print(f"{key}を開けませんでした: {file_path} / {error}")


def save_workbooks(
    workbooks_and_sheets: dict[str, tuple],
    file_paths: dict[str, Path],
) -> None:
    """ワークブックを元ファイルへ保存する。"""
    for key, (wb, _) in workbooks_and_sheets.items():
        wb.save(file_paths[key])
        print(f"{key}を保存しました: {file_paths[key]}")


def main() -> None:
    """情報を入力してもらい、ワークブックとワークシートをセットする。"""
    today = date.today()
    input_datas = input_report_datas()
    file_paths = input_file_paths()
    sheet_names = input_sheet_names()

    backup_excel_files(file_paths)
    set_workbooks_and_sheets = set_workbook_and_worksheet(file_paths, sheet_names)
    target_row = find_date_row(set_workbooks_and_sheets["date_row_report"][1], today, "A")

    if target_row is None:
        print(f"対象日 {today} が日付行レポートで見つかりませんでした。")
        return

    date_row_datas = pick_report_datas(input_datas, DATE_ROW_KEYS)
    label_cell_datas = pick_report_datas(input_datas, LABEL_CELL_KEYS)

    write_values_to_date_row(
        set_workbooks_and_sheets["date_row_report"][1],
        target_row,
        DATE_ROW_COLUMN_MAP,
        date_row_datas,
    )

    write_values_next_to_labels(set_workbooks_and_sheets["label_report_a"][1], label_cell_datas)
    write_values_next_to_labels(set_workbooks_and_sheets["label_report_b"][1], label_cell_datas)

    save_workbooks(set_workbooks_and_sheets, file_paths)
    open_excel_files(file_paths)


if __name__ == "__main__":
    main()
