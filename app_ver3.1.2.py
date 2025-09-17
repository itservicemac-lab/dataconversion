import streamlit as st
import pandas as pd
import re
import os
from pathlib import Path

# --- データ変換ロジック ---
# この関数は変更ありません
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
    data_df = pd.read_excel(uploaded_file, header=5, engine='openpyxl')
    
    data_df = data_df.loc[:, ~data_df.columns.str.contains('^※', na=False)]
    
    data_df = data_df.loc[:, data_df.columns != '合計']

    # --- 3. 縦持ちデータへの変換 (Melt) ---
    melted_df = pd.melt(
        data_df,
        id_vars=['勘定科目コード', '項目'], 
        var_name='月_raw',
        value_name='値'
    )

    # --- 4. データクレンジングと整形 ---
    melted_df['値'].fillna(0, inplace=True)
    melted_df['値'] = pd.to_numeric(melted_df['値'])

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
            if isinstance(month, (int, float)):
                year = fiscal_year_start + 1 if month <= 3 else fiscal_year_start
                return f"{year}-{month:02d}"
            else:
                return str(month)
    
    melted_df['年月'] = melted_df.apply(calculate_year_month, axis=1)

    # --- 5. メタデータと結合 ---
    melted_df['年度'] = fiscal_year_str
    melted_df['予算種別'] = budget_type
    melted_df['部門コード'] = dept_code
    melted_df['部門名'] = dept_name
    
    def update_month_with_fiscal_year(row):
        month = row['月']
        if month == '合計':
            return f"{fiscal_year_str}合計"
        else:
            return month
    
    melted_df['月'] = melted_df.apply(update_month_with_fiscal_year, axis=1)

    # --- 6. 最終的な整形 ---
    final_df = melted_df[[
        '年度',
        '部門コード',
        '部門名',
        '予算種別',
        '年月',
        '月',
        '勘定科目コード',
        '項目',
        '値'
    ]]
    
    return final_df

# --- 【削除】CSV自動保存関数は不要になったため削除 ---
# def save_csv_files(...):

# --- Streamlit UI部分 ---
st.set_page_config(page_title="横持ち→縦持ちデータ変換", layout="wide")

st.title("📈 横持ち→縦持ち データ変換ツール")
st.info("指定フォーマットのExcelファイルをアップロードすると、分析しやすい縦持ち形式のCSVデータに変換します。")

# --- 【削除】保存先フォルダの指定UIは削除 ---
# st.subheader("📁 保存先フォルダの指定")
# output_folder = st.text_input(...)

# --- セッション管理 ---
if 'upload_key' not in st.session_state:
    st.session_state.upload_key = 0

if 'converted_dfs' not in st.session_state:
    st.session_state.converted_dfs = {}

if 'previous_files' not in st.session_state:
    st.session_state.previous_files = []

# --- ファイルアップローダー ---
uploaded_files = st.file_uploader(
    "ここにExcelファイルをドラッグ＆ドロップしてください（複数選択可能）",
    type=['xlsx', 'xls'],
    accept_multiple_files=True,
    help="Excelファイル（.xlsx, .xls）のみ対応しています。",
    key=f"file_uploader_{st.session_state.upload_key}"
)

# ファイルが変更された場合の処理
current_files = [file.name for file in uploaded_files] if uploaded_files else []
files_changed = current_files != st.session_state.previous_files

if files_changed:
    st.session_state.converted_dfs = {}
    st.session_state.previous_files = current_files
    
    if uploaded_files:
        st.info("🔄 新しいファイルがアップロードされました。古いファイルは除外されました。")
    else:
        st.info("🗑️ ファイルが削除されました。")

if uploaded_files:
    st.write("---")
    st.subheader("📂 アップロードされたファイル")
    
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
    
    # --- 【変更】変換ボタンの処理 ---
    if st.button("🔄 変換を実行する", key="convert_button"):
        try:
            with st.spinner("変換処理を実行中です..."):
                st.session_state.converted_dfs = {}
                for file in valid_files:
                    df = convert_excel_to_vertical(file)
                    st.session_state.converted_dfs[file.name] = df
            # メッセージをダウンロード案内に変更
            st.success(f"✅ {len(valid_files)}個のファイルの変換が完了しました！以下でプレビューを確認し、ファイルをダウンロードしてください。")
            
            # --- 【削除】自動保存ロジックはすべて削除 ---
                
        except Exception as e:
            st.error(f"エラーが発生しました: {e}")
            st.error("詳細: ファイル形式が正しいか、またはファイルが破損していないか確認してください。")
            st.session_state.converted_dfs = {}

# --- 【変更】変換結果の表示とダウンロードボタン ---
if st.session_state.converted_dfs:
    st.write("---")
    st.subheader("📊 変換結果プレビューとダウンロード")
    
    # --- タブ表示とダウンロードボタン ---
    if len(st.session_state.converted_dfs) > 1:
        tab_names = list(st.session_state.converted_dfs.keys())
        tabs = st.tabs(tab_names)
        
        for i, (file_name, df) in enumerate(st.session_state.converted_dfs.items()):
            with tabs[i]:
                st.write(f"**{file_name}** の変換結果")
                st.dataframe(df)
                
                # ダウンロード用にCSVデータをメモリ上で作成
                csv_data = df.to_csv(index=False, encoding='utf-8-sig').encode('utf-8-sig')
                
                # ファイル名から拡張子を除去して新しいファイル名を生成
                base_name = os.path.splitext(file_name)[0]
                output_filename = f"{base_name}_vertical.csv"

                # ダウンロードボタンを追加
                st.download_button(
                    label=f"📥 {output_filename} をダウンロード",
                    data=csv_data,
                    file_name=output_filename,
                    mime='text/csv',
                    key=f"download_button_{i}" # 複数ボタンのキー重複を避ける
                )
    else:
        # 単一ファイルの場合
        file_name = list(st.session_state.converted_dfs.keys())[0]
        df = list(st.session_state.converted_dfs.values())[0]
        
        st.write(f"**{file_name}** の変換結果")
        st.dataframe(df)
        
        csv_data = df.to_csv(index=False, encoding='utf-8-sig').encode('utf-8-sig')
        
        base_name = os.path.splitext(file_name)[0]
        output_filename = f"{base_name}_vertical.csv"

        st.download_button(
            label=f"📥 {output_filename} をダウンロード",
            data=csv_data,
            file_name=output_filename,
            mime='text/csv'
        )