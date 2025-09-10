import streamlit as st
import pandas as pd
import re
import os
from pathlib import Path

# --- データ変換ロジック ---
def convert_excel_to_vertical(uploaded_file):
    """
    アップロードされたExcelファイルを読み込み、縦持ちデータに変換する。
    「勘定科目コード」列と「合計」列に対応。

    Args:
        uploaded_file: Streamlitのfile_uploaderでアップロードされたファイルオブジェクト

    Returns:
        pandas.DataFrame: 変換後のデータフレーム
    """
    # --- 1. メタデータの読み込み ---
    metadata_df = pd.read_excel(uploaded_file, header=None, engine='openpyxl')
    
    fiscal_year_str = str(metadata_df.iloc[0, 1])
    budget_type = metadata_df.iloc[1, 1]
    dept_code = metadata_df.iloc[2, 1]
    dept_name = metadata_df.iloc[3, 1]

    match = re.search(r'(\d{4})', fiscal_year_str)
    if not match:
        raise ValueError("B1セルの年度の形式が正しくありません (例: 2025年度)")
    fiscal_year_start = int(match.group(1))

    # --- 2. 横持ちデータの読み込み ---
    # ヘッダー行が6行目から7行目に変更されたことを想定
    data_df = pd.read_excel(uploaded_file, header=5, engine='openpyxl')
    
    # 不要なコメント列（例: 「※...」で始まる列）があれば除外
    data_df = data_df.loc[:, ~data_df.columns.str.contains('^※', na=False)]
    
    # 【変更】「合計」列を除外
    data_df = data_df.loc[:, data_df.columns != '合計']

    # --- 3. 縦持ちデータへの変換 (Melt) ---
    # 【変更】id_varsに「勘定科目コード」を追加、「合計」列も含める
    melted_df = pd.melt(
        data_df,
        id_vars=['勘定科目コード', '項目'], 
        var_name='月_raw',
        value_name='値'
    )

    # --- 4. データクレンジングと整形 ---
    melted_df['値'].fillna(0, inplace=True)
    melted_df['値'] = pd.to_numeric(melted_df['値'])

    # 【変更】「合計」列の処理を追加
    def extract_month_or_total(month_raw):
        if month_raw == '合計':
            return '合計'
        else:
            month_match = re.search(r'(\d+)', month_raw)
            return int(month_match.group(1)) if month_match else month_raw
    
    melted_df['月'] = melted_df['月_raw'].apply(extract_month_or_total)

    def calculate_year_month(row):
        month = row['月']
        if month == '合計':
            return f"{fiscal_year_str}合計"
        else:
            # 数値の場合のみ年度計算を実行
            if isinstance(month, (int, float)):
                year = fiscal_year_start + 1 if month <= 3 else fiscal_year_start
                return f"{year}-{month:02d}"
            else:
                # 数値でない場合はそのまま返す
                return str(month)
    
    melted_df['年月'] = melted_df.apply(calculate_year_month, axis=1)

    # --- 5. メタデータと結合 ---
    melted_df['年度'] = fiscal_year_str
    melted_df['予算種別'] = budget_type
    melted_df['部門コード'] = dept_code
    melted_df['部門名'] = dept_name
    
    # 【変更】「合計」の月カラムにも年度情報を追加
    def update_month_with_fiscal_year(row):
        month = row['月']
        if month == '合計':
            return f"{fiscal_year_str}合計"
        else:
            return month
    
    melted_df['月'] = melted_df.apply(update_month_with_fiscal_year, axis=1)

    # --- 6. 最終的な整形 ---
    # 【変更】出力列リストに「勘定科目コード」を追加
    final_df = melted_df[[
        '年度',
        '部門コード',
        '部門名',
        '予算種別',
        '年月',
        '月',
        '勘定科目コード', # この列を追加
        '項目',
        '値'
    ]]
    
    return final_df

# --- CSV自動保存関数 ---
def save_csv_files(converted_dfs, output_folder):
    """
    変換されたデータフレームをCSVファイルとして自動保存する
    
    Args:
        converted_dfs: 変換されたデータフレームの辞書
        output_folder: 保存先フォルダのパス
    """
    saved_files = []
    
    # 出力フォルダが存在しない場合は作成
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    
    for file_name, df in converted_dfs.items():
        # ファイル名から拡張子を除去して"_vertical"を追加
        base_name = os.path.splitext(file_name)[0]
        output_filename = f"{base_name}_vertical.csv"
        output_path = os.path.join(output_folder, output_filename)
        
        # CSVファイルとして保存
        df.to_csv(output_path, index=False, encoding='utf-8-sig')
        saved_files.append(output_path)
    
    return saved_files

# --- Streamlit UI部分 ---
st.set_page_config(page_title="横持ち→縦持ちデータ変換", layout="wide")

st.title("📈 横持ち→縦持ち データ変換ツール")
st.info("指定フォーマットのExcelファイルをアップロードすると、分析しやすい縦持ち形式のCSVデータに変換します。")

# 保存先フォルダの指定
st.subheader("📁 保存先フォルダの指定")
output_folder = st.text_input(
    "CSVファイルの保存先フォルダを入力してください:",
    value="./output",
    help="例: C:/Users/username/Documents/output または ./output"
)

if 'upload_key' not in st.session_state:
    st.session_state.upload_key = 0

if 'converted_dfs' not in st.session_state:
    st.session_state.converted_dfs = {}

if 'previous_files' not in st.session_state:
    st.session_state.previous_files = []

uploaded_files = st.file_uploader(
    "ここにExcelファイルをドラッグ＆ドロップしてください（複数選択可能）",
    type=['xlsx', 'xls'],
    accept_multiple_files=True,
    help="Excelファイル（.xlsx, .xls）のみ対応しています。CSVファイルは対応していません。",
    key=f"file_uploader_{st.session_state.upload_key}"
)

# ファイルが変更された場合の処理
current_files = [file.name for file in uploaded_files] if uploaded_files else []
files_changed = current_files != st.session_state.previous_files

if files_changed:
    # ファイルが変更された場合、セッション状態を完全にクリア
    st.session_state.converted_dfs = {}
    st.session_state.previous_files = current_files
    
    if uploaded_files:
        st.info("🔄 新しいファイルがアップロードされました。古いファイルは除外されました。")
    else:
        # ファイルが削除された場合
        st.info("🗑️ ファイルが削除されました。")

if uploaded_files:
    st.write("---")
    st.subheader("📂 アップロードされたファイル")
    
    # ファイル形式の確認
    valid_files = []
    invalid_files = []
    
    for file in uploaded_files:
        file_extension = os.path.splitext(file.name)[1].lower()
        if file_extension in ['.xlsx', '.xls']:
            valid_files.append(file)
            st.write(f"✅ ファイル名: `{file.name}` (形式: {file_extension})")
        else:
            invalid_files.append(file)
            st.write(f"❌ ファイル名: `{file.name}` (形式: {file_extension}) - 対応していないファイル形式です")
    
    if invalid_files:
        st.error(f"❌ {len(invalid_files)}個のファイルが対応していない形式です。Excelファイル（.xlsx, .xls）のみ対応しています。")
        st.stop()
    
    if st.button("🔄 変換を実行する", key="convert_button"):
        try:
            with st.spinner("変換処理を実行中です..."):
                st.session_state.converted_dfs = {}
                for file in valid_files:
                    df = convert_excel_to_vertical(file)
                    st.session_state.converted_dfs[file.name] = df
            st.success(f"✅ {len(valid_files)}個のファイルの変換が完了しました！")
            
            # 自動的にCSVファイルを保存
            if output_folder.strip():
                try:
                    saved_files = save_csv_files(st.session_state.converted_dfs, output_folder)
                    st.success(f"💾 CSVファイルが保存されました: {len(saved_files)}個のファイル")
                    for saved_file in saved_files:
                        st.write(f"  - `{saved_file}`")
                except Exception as e:
                    st.error(f"CSVファイルの保存中にエラーが発生しました: {e}")
            else:
                st.warning("保存先フォルダが指定されていません。")
                
        except Exception as e:
            st.error(f"エラーが発生しました: {e}")
            st.error("詳細: ファイル形式が正しいか、またはファイルが破損していないか確認してください。")
            st.session_state.converted_dfs = {}

if st.session_state.converted_dfs:
    st.write("---")
    st.subheader("📊 変換結果プレビュー")
    
    # タブで各ファイルの結果を表示
    if len(st.session_state.converted_dfs) > 1:
        tab_names = list(st.session_state.converted_dfs.keys())
        tabs = st.tabs(tab_names)
        
        for i, (file_name, df) in enumerate(st.session_state.converted_dfs.items()):
            with tabs[i]:
                st.write(f"**{file_name}** の変換結果")
                st.dataframe(df)
    else:
        # 単一ファイルの場合
        file_name = list(st.session_state.converted_dfs.keys())[0]
        df = list(st.session_state.converted_dfs.values())[0]
        
        st.write(f"**{file_name}** の変換結果")
        st.dataframe(df)

