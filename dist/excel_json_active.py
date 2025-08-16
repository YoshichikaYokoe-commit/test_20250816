import os
import sys
import shutil
import pandas as pd
from openpyxl import load_workbook
import subprocess

def process_excel_files(
    input_dir="json変換まえファイル",
    tmp_dir="作業用",
    output_dir="json書き出し",
    exe_name="excel_json.exe"
):
    # フォルダを必要に応じて作成
    os.makedirs(input_dir, exist_ok=True)
    os.makedirs(tmp_dir, exist_ok=True)
    os.makedirs(output_dir, exist_ok=True)

    temp_xlsx = os.path.join(tmp_dir, "__temp.xlsx")

    for filename in os.listdir(input_dir):
        if filename.endswith(".xlsx") and not filename.startswith("~$"):
            filepath = os.path.join(input_dir, filename)
            base_name = os.path.splitext(filename)[0]

            try:
                wb = load_workbook(filepath, data_only=True)
            except Exception as e:
                print(f"[SKIP] {filename} は読み込めませんでした: {e}")
                continue

            for sheet_name in wb.sheetnames:
                if sheet_name.lower().startswith("w"):
                    print(f"シート読み込み中: {sheet_name}")
                    df = pd.read_excel(filepath, sheet_name=sheet_name, engine="openpyxl",  header=0)
                    #df = df.loc[:, ~df.columns.str.contains('^Unnamed')]
                    df.columns = ["" if col.startswith("Unnamed") else col for col in df.columns]
                    # 一時ファイルに保存
                    df.to_excel(temp_xlsx, index=False)
                    json_name = f"{base_name}_{sheet_name}.json"
                    json_path = os.path.join(output_dir, json_name)

                    try:
                        # exe のパスを取得（EXE化対応）
                        exe_path = os.path.join(
                            getattr(sys, '_MEIPASS', os.path.dirname(__file__)),
                            exe_name
                        )

                        result = subprocess.run(
                            [exe_path, temp_xlsx],
                            capture_output=True,
                            text=True,
                            check=True
                        )

                        with open(json_path, "w", encoding="utf-8") as f:
                            f.write(result.stdout)
                        print(f"[OK] {json_name}")
                    except subprocess.CalledProcessError as e:
                        print(f"[ERR] {json_name} の処理に失敗しました。")
                        print(e.stderr)

    #一時フォルダごと削除
    if os.path.exists(tmp_dir):
        #shutil.rmtree(tmp_dir)
        print(f"[INFO] 一時フォルダ '{tmp_dir}' を削除しました。")

if __name__ == "__main__":
    process_excel_files()