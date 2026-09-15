import os
import re
import datetime
import json
import pandas as pd
from PIL import Image
import streamlit as st
from google import genai
from google.genai import types
from dotenv import load_dotenv
import shutil
import time
import uuid
import event_config

# .envファイルから環境変数をロード（開発時の利便性のため）
load_dotenv()

# Streamlitの画面構成をワイドに設定（左右並べて比較する十分な幅を確保するため）
st.set_page_config(
    page_title="AI-OCR 名刺管理システム",
    layout="wide",
    initial_sidebar_state="expanded"
)

# ===========================
# 定数定義（1箇所に集約）
# ===========================
EXCEL_A = "名刺リスト_感謝の集い.xlsx"
EXCEL_B = "名刺リスト_懇親ゴルフ.xlsx"
DIR_A = "auto_import_感謝の集い"
DIR_B = "auto_import_懇親ゴルフ"
IMAGE_DIR = "images"

# Excelのカラム定義をイベントごとに分けることで柔軟に対応
COLUMNS_A = [
    "登録日時", "ステータス", "会社名", "会社名（ふりがな）", "部署名", "役職", "氏名", "氏名（ふりがな）",
    "電話番号", "メールアドレス", "CCメールアドレス", "郵便番号", "住所", "建物名", "画像パス",
    "ID", "テーブル", "出欠",
    "【懇親ゴルフ会】参加有無", "ご連絡先情報の追加・変更希望確認", "ご担当者様情報（所属部署・役職・氏名）"
]

COLUMNS_B = [
    "登録日時", "ステータス", "会社名", "会社名（ふりがな）", "部署名", "役職", "氏名", "氏名（ふりがな）",
    "電話番号", "メールアドレス", "CCメールアドレス", "郵便番号", "住所", "建物名", "画像パス",
    "ID", "生年月日", "平均スコア", "出欠",
    "【感謝の集い】参加有無", "ご連絡先情報の追加・変更希望確認", "ご担当者様情報（所属部署・役職・氏名）"
]

# OCRプロンプトを共通化（自動読込・手動登録で同一のプロンプトを使う）
OCR_PROMPT = """
提供された名刺の画像から情報を抽出し、指定のJSON形式で出力してください。
情報が見つからない項目は空文字（""）にしてください。
余計な説明やマークダウン記法（```json など）は含めず、純粋なJSONオブジェクトのみを返してください。

JSONのキーと対応する値:
- company: 会社名
- department: 部署名
- position: 役職
- name: 氏名
- phone: 電話番号（携帯電話でも可、判別できればハイフンを入れる）
- email: メールアドレス
- postal_code: 郵便番号（判別できればハイフンを入れる）
- address: 住所
"""


# ===========================
# ユーティリティ関数
# ===========================
def sanitize_filename(text):
    """ファイル名に使用できない文字を除去する。
    パス区切り文字やOS予約文字を明示的に除外することで、
    日本語文字を含むファイル名でも安全に保存できるようにする。
    """
    if not text:
        return "unknown"
    cleaned = re.sub(r'[\\/:*?"<>|\x00-\x1f\s]+', '_', text).strip('_')
    return cleaned if cleaned else "unknown"


# ===========================
# 初期化・データ操作
# ===========================
def init_system():
    # 古いファイルやフォルダの自動移行（マイグレーション）
    old_new_mappings = [
        ("名刺リスト_イベントA.xlsx", EXCEL_A),
        ("名刺リスト_イベントB.xlsx", EXCEL_B),
        ("auto_import_A", DIR_A),
        ("auto_import_B", DIR_B)
    ]
    for old, new in old_new_mappings:
        if os.path.exists(old) and not os.path.exists(new):
            try:
                os.rename(old, new)
            except Exception as e:
                st.warning(f"「{old}」から「{new}」への移行（リネーム）に失敗しました: {e}")

    for d in [DIR_A, DIR_B, IMAGE_DIR]:
        if not os.path.exists(d):
            os.makedirs(d)

    for file, cols in [(EXCEL_A, COLUMNS_A), (EXCEL_B, COLUMNS_B)]:
        try:
            if not os.path.exists(file):
                df = pd.DataFrame(columns=cols)
                df.to_excel(file, index=False)
            else:
                # 既存ファイルのマイグレーション（カラム追加と位置調整）
                df = pd.read_excel(file)
                modified = False
                for col in cols:
                    if col not in df.columns:
                        col_idx = cols.index(col)
                        df.insert(loc=min(col_idx, len(df.columns)), column=col, value="" if col != "出欠" else 0)
                        modified = True
                
                # カラム順を整える（余分なカラムは末尾に残す）
                existing_cols = [c for c in cols if c in df.columns]
                extra_cols = [c for c in df.columns if c not in cols]
                df = df[existing_cols + extra_cols]
                
                if modified:
                    df.to_excel(file, index=False)
        except PermissionError:
            st.error(f"「{file}」が他のアプリで開かれているため、初期化・更新ができません。")

init_system()


def load_data(file_path):
    """Excelファイルから現在のデータを読み込む。ロック対策として一時コピーを経由する"""
    if os.path.exists(file_path):
        try:
            df = event_config.safe_read_excel(file_path)
        except Exception:
            df = pd.read_excel(file_path)
            
        # 「出欠」列の欠損値（NaN）や空文字を 0 に統一し、整数型にする
        if "出欠" in df.columns:
            df["出欠"] = df["出欠"].fillna(0)
            df["出欠"] = df["出欠"].replace('', 0)
            try:
                df["出欠"] = df["出欠"].astype(int)
            except Exception:
                pass
        # その他の文字列列の NaN を空文字に置換し、openpyxl書き込み時の型エラーを防ぐ
        for col in df.columns:
            if col != "出欠":
                df[col] = df[col].fillna("").astype(str)
        return df
    cols = COLUMNS_A if "感謝の集い" in file_path else COLUMNS_B
    return pd.DataFrame(columns=cols)


def generate_next_id(df, prefix):
    """Excelの現在のID列から次のIDを自動生成する。
    例：prefix='A-', df['ID']=['A-0001', 'A-0002'] -> 'A-0003'
    """
    if "ID" not in df.columns or df.empty:
        return f"{prefix}0001"

    valid_ids = []
    for val in df["ID"].dropna():
        val_str = str(val).strip()
        if val_str.startswith(prefix):
            num_part = val_str[len(prefix):]
            if num_part.isdigit():
                valid_ids.append(int(num_part))

    if not valid_ids:
        return f"{prefix}0001"

    next_num = max(valid_ids) + 1
    return f"{prefix}{next_num:04d}"


def delete_row(excel_file, idx):
    """データを物理削除するヘルパー関数"""
    try:
        df = load_data(excel_file)
        if idx in df.index:
            row_data = df.loc[idx]
            img_path = row_data["画像パス"]

            # 画像ファイルの削除
            if pd.notna(img_path) and os.path.exists(img_path):
                try:
                    os.remove(img_path)
                except Exception as e:
                    st.warning(f"名刺画像の削除に失敗しました（データは削除されます）: {e}")

            # 行の削除と保存
            df = df.drop(idx)
            df.to_excel(excel_file, index=False)
            return True
    except PermissionError:
        st.error(f"「{excel_file}」が他のアプリで開かれているため削除できません。ファイルを閉じてから再度お試しください。")
    except Exception as e:
        st.error(f"削除中にエラーが発生しました: {e}")
    return False


# 削除確認用のダイアログモーダル
@st.dialog("⚠️ データを完全に削除しますか？")
def show_delete_confirm_dialog(excel_file, idx, name):
    st.write(f"氏名: **{name} 様** のデータを削除しようとしています。")
    st.write("この操作を実行すると、Excel内のデータと関連する名刺画像ファイルが完全に消去されます。元に戻すことはできません。")

    col1, col2 = st.columns(2)
    with col1:
        if st.button("はい、削除します", type="primary", use_container_width=True):
            if delete_row(excel_file, idx):
                st.success("データを削除しました。")
                if 'selected_idx' in st.session_state:
                    st.session_state.selected_idx = None
                if 'selected_event' in st.session_state:
                    st.session_state.selected_event = None
                st.session_state.view_mode = "list"
                st.session_state.delete_target = None
                st.rerun()
    with col2:
        if st.button("キャンセル", use_container_width=True):
            st.session_state.delete_target = None
            st.rerun()


# ===========================
# UIレンダリング共通関数
# ===========================
def render_event_tab(excel_file, event_key, event_label):
    """イベントごとのタブ内コンテンツ（一覧表示）を描画する共通関数。
    タブAとタブBで約130行のコピペだった処理を1箇所にまとめることで、
    バグ修正やUI変更が1回の修正で済むようにした。
    """
    try:
        df = load_data(excel_file)

        # 件数の集計
        if not df.empty:
            total_count = len(df)
            # 確定件数："確定"、"送信済み"、"出席済"
            confirmed_count = len(df[df["ステータス"].isin(["確定", "送信済み", "出席済"])])
            # 未確定件数：それ以外すべて
            unconfirmed_count = total_count - confirmed_count
        else:
            total_count = 0
            confirmed_count = 0
            unconfirmed_count = 0

        # リッチなカード型UIの描画
        card_html = f"""
        <div style="display: flex; gap: 15px; margin-bottom: 20px; flex-wrap: wrap;">
            <div style="flex: 1; min-width: 150px; background: linear-gradient(135deg, #FFF9C4 0%, #FFF59D 100%); border-left: 5px solid #F57F17; padding: 15px; border-radius: 8px; box-shadow: 0 4px 6px rgba(0,0,0,0.05);">
                <div style="font-size: 0.9em; color: #5D4037; font-weight: bold;">⚠️ 未確定件数</div>
                <div style="font-size: 1.8em; color: #E65100; font-weight: bold; margin-top: 5px;">{unconfirmed_count} <span style="font-size: 0.6em; color: #5D4037;">件</span></div>
            </div>
            <div style="flex: 1; min-width: 150px; background: linear-gradient(135deg, #E8F5E9 0%, #C8E6C9 100%); border-left: 5px solid #1B5E20; padding: 15px; border-radius: 8px; box-shadow: 0 4px 6px rgba(0,0,0,0.05);">
                <div style="font-size: 0.9em; color: #1B5E20; font-weight: bold;">✅ 確定件数</div>
                <div style="font-size: 1.8em; color: #0D5302; font-weight: bold; margin-top: 5px;">{confirmed_count} <span style="font-size: 0.6em; color: #1B5E20;">件</span></div>
            </div>
            <div style="flex: 1; min-width: 150px; background: linear-gradient(135deg, #E3F2FD 0%, #BBDEFB 100%); border-left: 5px solid #0D47A1; padding: 15px; border-radius: 8px; box-shadow: 0 4px 6px rgba(0,0,0,0.05);">
                <div style="font-size: 0.9em; color: #0D47A1; font-weight: bold;">📊 総登録件数</div>
                <div style="font-size: 1.8em; color: #002171; font-weight: bold; margin-top: 5px;">{total_count} <span style="font-size: 0.6em; color: #0D47A1;">件</span></div>
            </div>
        </div>
        """
        st.markdown(card_html, unsafe_allow_html=True)

        # 直接開くボタン
        if st.button(f"🟢 {event_label}のExcelファイルを直接開く", key=f"open_btn_{event_key}", use_container_width=True):
            try:
                os.startfile(excel_file)
                st.toast("Excelファイルを起動しました。")
            except Exception as e:
                st.error(f"Excelファイルを開くことができませんでした: {e}")

        if not df.empty and len(df) > 0:
            # テーブルヘッダー
            # テーブルヘッダーの描画（イベント別のカラム構成）
            if event_key == "A":
                # 操作、削除、ステータス、テーブル、会社名、会社名（ふりがな）、部署名、役職、氏名、氏名（ふりがな）
                col_widths = [0.6, 0.6, 1.2, 1.0, 1.8, 1.5, 1.2, 1.0, 1.2, 1.2]
                cols = st.columns(col_widths)
                cols[0].write("**操作**")
                cols[1].write("**削除**")
                cols[2].write("**ステータス**")
                cols[3].write("**テーブル**")
                cols[4].write("**会社名**")
                cols[5].write("**会社名（ふりがな）**")
                cols[6].write("**部署名**")
                cols[7].write("**役職**")
                cols[8].write("**氏名**")
                cols[9].write("**氏名（ふりがな）**")
            else:
                # 操作、削除、ステータス、会社名、会社名（ふりがな）、部署名、役職、氏名、氏名（ふりがな）、生年月日、平均スコア
                col_widths = [0.6, 0.6, 1.1, 1.6, 1.4, 1.2, 1.0, 1.2, 1.2, 1.1, 0.9]
                cols = st.columns(col_widths)
                cols[0].write("**操作**")
                cols[1].write("**削除**")
                cols[2].write("**ステータス**")
                cols[3].write("**会社名**")
                cols[4].write("**会社名（ふりがな）**")
                cols[5].write("**部署名**")
                cols[6].write("**役職**")
                cols[7].write("**氏名**")
                cols[8].write("**氏名（ふりがな）**")
                cols[9].write("**生年月日**")
                cols[10].write("**平均スコア**")

            st.markdown("<hr style='margin: 5px 0 10px 0;'>", unsafe_allow_html=True)

            # リスト表示（降順で表示：最新が上にくるように反転、空行・凡例行は除外）
            valid_mask = df.apply(lambda r: event_config.is_valid_participant(r, "氏名", "会社名"), axis=1)
            df_display = df[valid_mask].iloc[::-1]
            for orig_idx, row in df_display.iterrows():
                status = row["ステータス"]
                if status == "確定":
                    bg_color = "#E8F5E9"  # 薄い緑
                    text_color = "#1B5E20" # 濃い緑
                elif status == "送信済み":
                    bg_color = "#E3F2FD"  # 薄い青
                    text_color = "#0D47A1" # 濃い青
                elif status == "出席済":
                    bg_color = "#F3E5F5"  # 薄い紫
                    text_color = "#4A148C" # 濃い紫
                else:
                    bg_color = "#FFF9C4"  # 薄い黄（未確定）
                    text_color = "#F57F17" # 濃い黄

                if event_key == "A":
                    row_cols = st.columns(col_widths)
                    with row_cols[0]:
                        if st.button("確認", key=f"btn_{event_key}_conf_{orig_idx}"):
                            st.session_state.selected_idx = orig_idx
                            st.session_state.selected_event = event_key
                            st.session_state.view_mode = "detail"
                            st.rerun()
                    with row_cols[1]:
                        if st.button("削除", key=f"btn_{event_key}_del_{orig_idx}"):
                            st.session_state.delete_target = {"idx": orig_idx, "event": event_key, "name": row["氏名"]}
                            st.rerun()
                    with row_cols[2]:
                        st.markdown(f"<div style='background-color: {bg_color}; color: {text_color}; padding: 6px; border-radius: 4px; text-align: center; font-weight: bold;'>{status}</div>", unsafe_allow_html=True)
                    with row_cols[3]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('テーブル', '')}</div>", unsafe_allow_html=True)
                    with row_cols[4]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row['会社名']}</div>", unsafe_allow_html=True)
                    with row_cols[5]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('会社名（ふりがな）', '')}</div>", unsafe_allow_html=True)
                    with row_cols[6]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('部署名', '')}</div>", unsafe_allow_html=True)
                    with row_cols[7]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('役職', '')}</div>", unsafe_allow_html=True)
                    with row_cols[8]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row['氏名']}</div>", unsafe_allow_html=True)
                    with row_cols[9]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('氏名（ふりがな）', '')}</div>", unsafe_allow_html=True)
                else:
                    row_cols = st.columns(col_widths)
                    with row_cols[0]:
                        if st.button("確認", key=f"btn_{event_key}_conf_{orig_idx}"):
                            st.session_state.selected_idx = orig_idx
                            st.session_state.selected_event = event_key
                            st.session_state.view_mode = "detail"
                            st.rerun()
                    with row_cols[1]:
                        if st.button("削除", key=f"btn_{event_key}_del_{orig_idx}"):
                            st.session_state.delete_target = {"idx": orig_idx, "event": event_key, "name": row["氏名"]}
                            st.rerun()
                    with row_cols[2]:
                        st.markdown(f"<div style='background-color: {bg_color}; color: {text_color}; padding: 6px; border-radius: 4px; text-align: center; font-weight: bold;'>{status}</div>", unsafe_allow_html=True)
                    with row_cols[3]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row['会社名']}</div>", unsafe_allow_html=True)
                    with row_cols[4]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('会社名（ふりがな）', '')}</div>", unsafe_allow_html=True)
                    with row_cols[5]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('部署名', '')}</div>", unsafe_allow_html=True)
                    with row_cols[6]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('役職', '')}</div>", unsafe_allow_html=True)
                    with row_cols[7]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row['氏名']}</div>", unsafe_allow_html=True)
                    with row_cols[8]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('氏名（ふりがな）', '')}</div>", unsafe_allow_html=True)
                    with row_cols[9]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('生年月日', '')}</div>", unsafe_allow_html=True)
                    with row_cols[10]:
                        st.markdown(f"<div style='background-color: {bg_color}; padding: 6px; border-radius: 4px;'>{row.get('平均スコア', '')}</div>", unsafe_allow_html=True)
        else:
            st.info("登録済みの名刺データはまだありません。")
    except PermissionError:
        st.warning("Excelファイルが開かれているため、現在登録されているデータを画面に表示できません。")
    except Exception as e:
        st.error(f"データ表示中にエラーが発生しました: {e}")


# ===========================
# メインUI
# ===========================

# APIキーの設定（環境変数から優先取得し、なければサイドバーで入力を促す）
api_key = os.getenv("GEMINI_API_KEY")

st.sidebar.title("🛠 設定")
if not api_key:
    api_key_input = st.sidebar.text_input("Gemini API キーを入力してください:", type="password")
    if api_key_input:
        api_key = api_key_input
else:
    st.sidebar.success("APIキーがロードされました。")

st.title("📇 AI-OCR 名刺管理システム")
st.write("名刺の画像をアップロードまたはフォルダ自動読込し、イベント別にExcelファイルへ追加・管理します。")

# セッション状態の初期化（未使用の変数は削除済み）
if 'view_mode' not in st.session_state:
    st.session_state.view_mode = "list"  # "list" または "detail"
if 'selected_idx' not in st.session_state:
    st.session_state.selected_idx = None
if 'selected_event' not in st.session_state:
    st.session_state.selected_event = None  # "A" または "B"
if 'ocr_data' not in st.session_state:
    st.session_state.ocr_data = None
if 'uploaded_file_name' not in st.session_state:
    st.session_state.uploaded_file_name = None
if 'active_tab' not in st.session_state:
    st.session_state.active_tab = 0
if 'delete_target' not in st.session_state:
    st.session_state.delete_target = None
if 'uploader_key' not in st.session_state:
    st.session_state.uploader_key = 0

# 削除ダイアログの監視と呼び出し
if st.session_state.delete_target:
    excel_file = EXCEL_A if st.session_state.delete_target["event"] == "A" else EXCEL_B
    show_delete_confirm_dialog(
        excel_file,
        st.session_state.delete_target["idx"],
        st.session_state.delete_target["name"]
    )

# 自動インポートを実行する関数
def run_auto_import(directory, excel_file, event_label):
    if not api_key:
        st.error("APIキーが設定されていません。自動インポートを中止しました。")
        return

    supported_ext = (".jpg", ".jpeg", ".png")
    files = [f for f in os.listdir(directory) if f.lower().endswith(supported_ext)]

    if not files:
        st.info(f"📂 {directory} に未処理の画像ファイルはありません。")
        return

    client = genai.Client(api_key=api_key)

    # 最初にファイル書き込みが可能かチェック（ロックされていれば即中断）
    try:
        df_test = load_data(excel_file)
        df_test.to_excel(excel_file, index=False)
    except PermissionError:
        st.error(f"「{excel_file}」が開かれているため、自動インポートを開始できません。ファイルを閉じてから再度実行してください。")
        return
    except Exception as e:
        st.error(f"Excelファイルの確認中にエラーが発生しました: {e}")
        return

    progress_bar = st.progress(0)
    status_text = st.empty()

    prefix = "A-" if event_label == "感謝の集い" else "B-"
    success_count = 0
    for idx, filename in enumerate(files):
        status_text.write(f"【{event_label}】 {filename} を処理中 ({idx+1}/{len(files)})...")
        file_path = os.path.join(directory, filename)

        try:
            # 常に最新のデータをロードして同期
            df = load_data(excel_file)
            
            image = Image.open(file_path)

            response = client.models.generate_content(
                model="gemini-2.5-flash",
                contents=[OCR_PROMPT, image],
                config=types.GenerateContentConfig(
                    response_mime_type="application/json"
                )
            )

            ocr_res = json.loads(response.text)

            # 画像の退避保存（安全なファイル名に変換）
            fn_company = sanitize_filename(ocr_res.get("company", ""))
            fn_name = sanitize_filename(ocr_res.get("name", ""))
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

            new_img_filename = f"{fn_company}_{fn_name}_{timestamp}_{idx}.jpg"
            
            # イベントごとに退避フォルダを分ける
            event_sub_dir = "event_kansha" if event_label == "感謝の集い" else "event_golf"
            save_dir = os.path.join(IMAGE_DIR, event_sub_dir)
            os.makedirs(save_dir, exist_ok=True)
            
            dest_img_path = os.path.join(save_dir, new_img_filename)

            if image.mode != "RGB":
                image = image.convert("RGB")
            image.save(dest_img_path, "JPEG")
            image.close()

            now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            next_id = generate_next_id(df, prefix)
            cols = COLUMNS_A if event_label == "感謝の集い" else COLUMNS_B
            # 58期のデータからふりがなを自動補完
            c_name = ocr_res.get("company", "")
            p_name = ocr_res.get("name", "")
            ref_c_kana, ref_p_kana = event_config.lookup_reference_furigana(c_name, p_name)

            new_row = {}
            for col in cols:
                if col == "登録日時":
                    new_row[col] = now_str
                elif col == "ステータス":
                    new_row[col] = "未確定"
                elif col == "会社名":
                    new_row[col] = c_name
                elif col == "会社名（ふりがな）":
                    new_row[col] = ref_c_kana if ref_c_kana else ""
                elif col == "部署名":
                    new_row[col] = ocr_res.get("department", "")
                elif col == "役職":
                    new_row[col] = ocr_res.get("position", "")
                elif col == "氏名":
                    new_row[col] = p_name
                elif col == "氏名（ふりがな）":
                    new_row[col] = ref_p_kana if ref_p_kana else ""
                elif col == "電話番号":
                    new_row[col] = ocr_res.get("phone", "")
                elif col == "メールアドレス":
                    new_row[col] = ocr_res.get("email", "")
                elif col == "郵便番号":
                    new_row[col] = ocr_res.get("postal_code", "")
                elif col == "住所":
                    new_row[col] = ocr_res.get("address", "")
                elif col == "画像パス":
                    new_row[col] = dest_img_path
                elif col == "ID":
                    new_row[col] = next_id
                elif col == "出欠":
                    new_row[col] = 0
                else:
                    new_row[col] = ""

            df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
            
            # Excelに保存（ここでエラーならPermissionErrorになり、ファイルは削除されない）
            df.to_excel(excel_file, index=False)
            
            # 保存成功後にのみ、元の画像ファイルを削除
            os.remove(file_path)
            success_count += 1

        except PermissionError:
            st.error(f"「{excel_file}」への書き込みに失敗しました。ファイルが他のアプリで開かれています。処理を中断しました。")
            break
        except Exception as e:
            st.error(f"ファイル {filename} の処理中にエラーが発生しました: {e}")

        progress_bar.progress((idx + 1) / len(files))

    if success_count > 0:
        st.success(f"【{event_label}】自動読込が完了しました。新規読込: {success_count}件")
    else:
        st.warning(f"【{event_label}】新規に登録されたデータはありませんでした。")

    status_text.empty()
    progress_bar.empty()
    st.rerun()

# -----------------
# 1. 一覧表示モード
# -----------------
if st.session_state.view_mode == "list":

    # 手動登録セクション
    with st.expander("➕ 手動で名刺を登録する (ドラッグ＆ドロップ)", expanded=False):
        manual_event = st.radio("登録先イベントを選択", ["感謝の集い", "懇親ゴルフ"], horizontal=True)
        uploaded_file = st.file_uploader(
            "名刺画像をアップロードしてください（手動登録）",
            type=["jpg", "jpeg", "png"],
            key=f"manual_uploader_{st.session_state.uploader_key}"
        )

        # 手動スキャン処理の関数定義
        def scan_manual_card(image):
            if not api_key:
                st.error("APIキーが設定されていません。")
                return None
            with st.spinner("手動アップロード画像をスキャン中..."):
                try:
                    client = genai.Client(api_key=api_key)
                    response = client.models.generate_content(
                        model="gemini-2.5-flash",
                        contents=[OCR_PROMPT, image],
                        config=types.GenerateContentConfig(
                            response_mime_type="application/json"
                        )
                    )
                    return json.loads(response.text)
                except Exception as e:
                    st.error(f"手動スキャン中にエラーが発生しました: {e}")
                    return None

        if uploaded_file is not None:
            if st.session_state.uploaded_file_name != uploaded_file.name:
                try:
                    image = Image.open(uploaded_file)
                    result = scan_manual_card(image)
                    if result:
                        st.session_state.ocr_data = result
                        st.session_state.uploaded_file_name = uploaded_file.name
                except Exception as e:
                    st.error(f"画像の読み込みに失敗しました: {e}")

            if st.session_state.ocr_data:
                col1, col2 = st.columns(2)
                with col1:
                    st.subheader("📸 画像")
                    try:
                        image = Image.open(uploaded_file)
                        st.image(image, use_container_width=True)
                    except Exception as e:
                        st.error(f"画像の表示エラー: {e}")
                with col2:
                    st.subheader("📝 読込データ (手動登録確認)")
                    with st.form("manual_edit_form"):
                        ocr_company = st.session_state.ocr_data.get("company", "")
                        ocr_name = st.session_state.ocr_data.get("name", "")
                        ref_c_kana, ref_p_kana = event_config.lookup_reference_furigana(ocr_company, ocr_name)

                        company = st.text_input("会社名", value=ocr_company)
                        company_kana = st.text_input("会社名（ふりがな）", value=ref_c_kana if ref_c_kana else "")
                        department = st.text_input("部署名", value=st.session_state.ocr_data.get("department", ""))
                        position = st.text_input("役職", value=st.session_state.ocr_data.get("position", ""))
                        name = st.text_input("氏名", value=ocr_name)
                        furigana = st.text_input("氏名（ふりがな）", value=ref_p_kana if ref_p_kana else "")
                        phone = st.text_input("電話番号", value=st.session_state.ocr_data.get("phone", ""))
                        email = st.text_input("メールアドレス", value=st.session_state.ocr_data.get("email", ""))
                        cc_email = st.text_input("CCメールアドレス", value="")
                        postal_code = st.text_input("郵便番号", value=st.session_state.ocr_data.get("postal_code", ""))
                        address = st.text_input("住所", value=st.session_state.ocr_data.get("address", ""))
                        building = st.text_input("建物名", value="")
                        seat_label = "テーブル (任意)" if manual_event == "感謝の集い" else "コース (任意)"
                        seat = st.text_input(seat_label, value="")

                        if manual_event == "懇親ゴルフ":
                            birthday = st.text_input("生年月日（9999/99/999)", value="")
                            score = st.text_input("平均スコア", value="")
                        else:
                            birthday = ""
                            score = ""

                        submit_button = st.form_submit_button("Excelに確定登録")

                        if submit_button:
                            # もし入力欄が空白であれば、登録直前に58期データベースから再補完を試みる
                            temp_furigana = furigana.strip()
                            temp_company_kana = company_kana.strip()
                            
                            if not temp_furigana or not temp_company_kana:
                                ref_c, ref_p = event_config.lookup_reference_furigana(company.strip(), name.strip())
                                if not temp_furigana and ref_p:
                                    temp_furigana = ref_p
                                if not temp_company_kana and ref_c:
                                    temp_company_kana = ref_c

                            if not temp_furigana:
                                st.error("⚠️ 「氏名（ふりがな）」が入力されていません。ふりがなを入力してから登録してください。（データは登録されません）")
                            else:
                                excel_file = EXCEL_A if manual_event == "感謝の集い" else EXCEL_B
                                now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                                # 画像の保存（安全なファイル名に変換）
                                fn_company = sanitize_filename(company)
                                fn_name = sanitize_filename(name)
                                timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

                                img_filename = f"{fn_company}_{fn_name}_{timestamp}.jpg"
                                
                                # イベントごとに退避フォルダを分ける
                                event_sub_dir = "event_kansha" if manual_event == "感謝の集い" else "event_golf"
                                save_dir = os.path.join(IMAGE_DIR, event_sub_dir)
                                os.makedirs(save_dir, exist_ok=True)
                                
                                img_path = os.path.join(save_dir, img_filename)

                                try:
                                    image = Image.open(uploaded_file)
                                    if image.mode != "RGB":
                                        image = image.convert("RGB")
                                    image.save(img_path, "JPEG")

                                    df = load_data(excel_file)
                                    prefix = "A-" if manual_event == "感謝の集い" else "B-"
                                    next_id = generate_next_id(df, prefix)

                                    cols = COLUMNS_A if manual_event == "感謝の集い" else COLUMNS_B
                                    new_row = {}
                                    for col in cols:
                                        if col == "登録日時":
                                            new_row[col] = now_str
                                        elif col == "ステータス":
                                            new_row[col] = "確定"
                                        elif col == "会社名":
                                            new_row[col] = company.strip()
                                        elif col == "会社名（ふりがな）":
                                            new_row[col] = temp_company_kana
                                        elif col == "部署名":
                                            new_row[col] = department.strip()
                                        elif col == "役職":
                                            new_row[col] = position.strip()
                                        elif col == "氏名":
                                            new_row[col] = name.strip()
                                        elif col == "氏名（ふりがな）":
                                            new_row[col] = temp_furigana
                                        elif col == "電話番号":
                                            new_row[col] = phone.strip()
                                        elif col == "メールアドレス":
                                            new_row[col] = email.strip()
                                        elif col == "CCメールアドレス":
                                            new_row[col] = cc_email.strip()
                                        elif col == "郵便番号":
                                            new_row[col] = postal_code.strip()
                                        elif col == "住所":
                                            new_row[col] = address.strip()
                                        elif col == "建物名":
                                            new_row[col] = building.strip()
                                        elif col == "画像パス":
                                            new_row[col] = img_path
                                        elif col == "ID":
                                            new_row[col] = next_id
                                        elif col in ["テーブル", "コース"]:
                                            new_row[col] = seat.strip()
                                        elif col == "出欠":
                                            new_row[col] = 0
                                        elif col == "生年月日" and manual_event == "懇親ゴルフ":
                                            new_row[col] = birthday.strip()
                                        elif col == "平均スコア" and manual_event == "懇親ゴルフ":
                                            new_row[col] = score.strip()
                                        else:
                                            new_row[col] = ""
                                    df = pd.concat([df, pd.DataFrame([new_row])], ignore_index=True)
                                    df.to_excel(excel_file, index=False)

                                    st.success(f"{manual_event} に確定データとして追加しました。")
                                    st.session_state.ocr_data = {}
                                    st.session_state.active_tab = 0 if manual_event == "感謝の集い" else 1
                                    st.rerun()
                                except PermissionError:
                                    st.error(f"「{excel_file}」が開かれているため保存できません。")
                                except Exception as e:
                                    st.error(f"保存エラー: {e}")

    # 自動読込セクション
    st.subheader("📂 フォルダ自動読込")
    col_import_a, col_import_b = st.columns(2)
    with col_import_a:
        st.markdown(f"**感謝の集い 読込フォルダ**: `{DIR_A}/`")
        files_a = [f for f in os.listdir(DIR_A) if f.lower().endswith((".jpg", ".jpeg", ".png"))]
        st.write(f"未処理の画像: **{len(files_a)}** 件")
        if st.button("感謝の集いのフォルダから自動読込を実行", disabled=len(files_a)==0):
            run_auto_import(DIR_A, EXCEL_A, "感謝の集い")

    with col_import_b:
        st.markdown(f"**懇親ゴルフ 読込フォルダ**: `{DIR_B}/`")
        files_b = [f for f in os.listdir(DIR_B) if f.lower().endswith((".jpg", ".jpeg", ".png"))]
        st.write(f"未処理の画像: **{len(files_b)}** 件")
        if st.button("懇親ゴルフのフォルダから自動読込を実行", disabled=len(files_b)==0):
            run_auto_import(DIR_B, EXCEL_B, "懇親ゴルフ")

    st.divider()

    # タブ切り替え表示（共通関数を使って描画）
    tab_a, tab_b = st.tabs(["🎪 感謝の集い の名刺リスト", "🎪 懇親ゴルフ の名刺リスト"])

    with tab_a:
        render_event_tab(EXCEL_A, "A", "感謝の集い")

    with tab_b:
        render_event_tab(EXCEL_B, "B", "懇親ゴルフ")

# -----------------
# 2. 詳細確認・修正モード
# -----------------
elif st.session_state.view_mode == "detail":
    # 画面上部に戻るボタンを配置（わかりやすさ改善）
    col_back, col_space = st.columns([2, 8])
    with col_back:
        if st.button("← 一覧画面に戻る", use_container_width=True):
            st.session_state.view_mode = "list"
            st.session_state.selected_idx = None
            st.session_state.selected_event = None
            st.rerun()

    excel_file = EXCEL_A if st.session_state.selected_event == "A" else EXCEL_B
    event_label = "感謝の集い" if st.session_state.selected_event == "A" else "懇親ゴルフ"
    st.subheader(f"🔍 名刺データの参照・修正 ({event_label})")

    try:
        df = load_data(excel_file)

        # 選択された行のデータを取得（label-based indexで安全にアクセス）
        if st.session_state.selected_idx not in df.index:
            st.error("指定されたデータが見つかりません。削除された可能性があります。")
            if st.button("一覧に戻る"):
                st.session_state.view_mode = "list"
                st.session_state.selected_idx = None
                st.session_state.selected_event = None
                st.rerun()
        else:
            row_data = df.loc[st.session_state.selected_idx]

            col1, col2 = st.columns(2)

            with col1:
                st.subheader("📸 元画像 (スキャンデータ)")
                img_path = row_data["画像パス"]
                if pd.notna(img_path) and os.path.exists(img_path):
                    try:
                        # 画像の回転操作（上部に配置）
                        rot_col1, rot_col2 = st.columns(2)
                        with rot_col1:
                            if st.button("🔄 左に90度回転", key="rotate_left", use_container_width=True):
                                try:
                                    with Image.open(img_path) as im:
                                        rotated_im = im.rotate(90, expand=True)
                                        if rotated_im.mode != "RGB" and img_path.lower().endswith((".jpg", ".jpeg")):
                                            rotated_im = rotated_im.convert("RGB")
                                        rotated_im.save(img_path)
                                    st.rerun()
                                except Exception as e:
                                    st.error(f"回転処理中にエラーが発生しました: {e}")
                        with rot_col2:
                            if st.button("🔄 右に90度回転", key="rotate_right", use_container_width=True):
                                try:
                                    with Image.open(img_path) as im:
                                        rotated_im = im.rotate(-90, expand=True)
                                        if rotated_im.mode != "RGB" and img_path.lower().endswith((".jpg", ".jpeg")):
                                            rotated_im = rotated_im.convert("RGB")
                                        rotated_im.save(img_path)
                                    st.rerun()
                                except Exception as e:
                                    st.error(f"回転処理中にエラーが発生しました: {e}")

                        # 画像表示
                        with Image.open(img_path) as img:
                            st.image(img, use_container_width=True)
                    except Exception as e:
                        st.error(f"画像の表示に失敗しました: {e}")
                else:
                    st.warning("スキャンされた画像ファイルが見つかりません。")

            with col2:
                st.subheader("📝 データ詳細・編集")

                with st.form("detail_edit_form"):
                    c_val = str(row_data.get("会社名", "")) if pd.notna(row_data.get("会社名")) else ""
                    p_val = str(row_data.get("氏名", "")) if pd.notna(row_data.get("氏名")) else ""
                    
                    c_kana_val = str(row_data.get("会社名（ふりがな）", "")) if pd.notna(row_data.get("会社名（ふりがな）")) else ""
                    p_kana_val = str(row_data.get("氏名（ふりがな）", "")) if pd.notna(row_data.get("氏名（ふりがな）")) else ""
                    
                    # 登録データにふりがな情報が欠落している場合、58期データベースから補完を試みる
                    if not c_kana_val.strip() or not p_kana_val.strip():
                        ref_c, ref_p = event_config.lookup_reference_furigana(c_val, p_val)
                        if not c_kana_val.strip() and ref_c:
                            c_kana_val = ref_c
                        if not p_kana_val.strip() and ref_p:
                            p_kana_val = ref_p
                            
                    company = st.text_input("会社名", value=c_val)
                    company_kana = st.text_input("会社名（ふりがな）", value=c_kana_val)
                    department = st.text_input("部署名", value=str(row_data.get("部署名", "")) if pd.notna(row_data.get("部署名")) else "")
                    position = st.text_input("役職", value=str(row_data.get("役職", "")) if pd.notna(row_data.get("役職")) else "")
                    name = st.text_input("氏名", value=p_val)
                    furigana = st.text_input("氏名（ふりがな）", value=p_kana_val)
                    phone = st.text_input("電話番号", value=str(row_data.get("電話番号", "")) if pd.notna(row_data.get("電話番号")) else "")
                    email = st.text_input("メールアドレス", value=str(row_data.get("メールアドレス", "")) if pd.notna(row_data.get("メールアドレス")) else "")
                    cc_email = st.text_input("CCメールアドレス", value=str(row_data.get("CCメールアドレス", "")) if pd.notna(row_data.get("CCメールアドレス")) else "")
                    postal_code = st.text_input("郵便番号", value=str(row_data.get("郵便番号", "")) if pd.notna(row_data.get("郵便番号")) else "")
                    address = st.text_input("住所", value=str(row_data.get("住所", "")) if pd.notna(row_data.get("住所")) else "")
                    building = st.text_input("建物名", value=str(row_data.get("建物名", "")) if pd.notna(row_data.get("建物名")) else "")
                    if st.session_state.selected_event == "A":
                        seat = st.text_input("テーブル (任意)", value=str(row_data.get("テーブル", "")) if pd.notna(row_data.get("テーブル")) else "")
                    else:
                        seat = ""
                    
                    if st.session_state.selected_event == "B":
                        birthday = st.text_input("生年月日（9999/99/999)", value=str(row_data.get("生年月日", "")) if pd.notna(row_data.get("生年月日")) else "")
                        score = st.text_input("平均スコア", value=str(row_data.get("平均スコア", "")) if pd.notna(row_data.get("平均スコア")) else "")
                    else:
                        birthday = ""
                        score = ""
                    
                    # ステータスの手動選択
                    current_status = str(row_data.get("ステータス", "")).strip() if pd.notna(row_data.get("ステータス")) else "未確定"
                    status_options = ["未確定", "確定", "送信済み", "出席済"]
                    status_index = status_options.index(current_status) if current_status in status_options else 0
                    status = st.selectbox("ステータス", options=status_options, index=status_index)

                    submit_confirm = st.form_submit_button("保存 (Excelに登録/更新)", use_container_width=True)

                    if submit_confirm:
                        # 保存時にふりがなが空白の場合、再度58期データベースから検索して補完する
                        temp_furigana = furigana.strip()
                        temp_company_kana = company_kana.strip()
                        
                        if not temp_furigana or not temp_company_kana:
                            ref_c, ref_p = event_config.lookup_reference_furigana(company.strip(), name.strip())
                            if not temp_furigana and ref_p:
                                temp_furigana = ref_p
                            if not temp_company_kana and ref_c:
                                temp_company_kana = ref_c

                        if not temp_furigana:
                            st.error("⚠️ 「氏名（ふりがな）」が入力されていません。ふりがなを入力してから保存してください。（ステータスは更新されません）")
                        else:
                            df.loc[st.session_state.selected_idx, "会社名"] = company.strip()
                            df.loc[st.session_state.selected_idx, "会社名（ふりがな）"] = temp_company_kana
                            df.loc[st.session_state.selected_idx, "部署名"] = department.strip()
                            df.loc[st.session_state.selected_idx, "役職"] = position.strip()
                            df.loc[st.session_state.selected_idx, "氏名"] = name.strip()
                            df.loc[st.session_state.selected_idx, "氏名（ふりがな）"] = temp_furigana
                            df.loc[st.session_state.selected_idx, "電話番号"] = phone.strip()
                            df.loc[st.session_state.selected_idx, "メールアドレス"] = email.strip()
                            df.loc[st.session_state.selected_idx, "CCメールアドレス"] = cc_email.strip()
                            df.loc[st.session_state.selected_idx, "郵便番号"] = postal_code.strip()
                            df.loc[st.session_state.selected_idx, "住所"] = address.strip()
                            df.loc[st.session_state.selected_idx, "建物名"] = building.strip()
                            if st.session_state.selected_event == "A":
                                df.loc[st.session_state.selected_idx, "テーブル"] = seat.strip()
                            df.loc[st.session_state.selected_idx, "ステータス"] = status
                            df.loc[st.session_state.selected_idx, "登録日時"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                            if st.session_state.selected_event == "B":
                                df.loc[st.session_state.selected_idx, "生年月日"] = birthday.strip()
                                df.loc[st.session_state.selected_idx, "平均スコア"] = score.strip()

                            # IDが何らかの理由で空の場合は補完する
                            if pd.isna(df.loc[st.session_state.selected_idx, "ID"]) or df.loc[st.session_state.selected_idx, "ID"] == "":
                                prefix = "A-" if st.session_state.selected_event == "A" else "B-"
                                df.loc[st.session_state.selected_idx, "ID"] = generate_next_id(df, prefix)

                            try:
                                df.to_excel(excel_file, index=False)
                                st.success("名刺データを保存・更新しました。")
                                st.session_state.view_mode = "list"
                                st.session_state.selected_idx = None
                                st.session_state.selected_event = None
                                st.rerun()
                            except PermissionError:
                                st.error(f"「{excel_file}」が他のアプリで開かれているため書き込みできません。ファイルを閉じてから再度お試しください。")

                # データの削除（詳細画面から削除可能にする）
                st.divider()
                st.subheader("⚠️ データの削除")
                if st.button("🚨 この名刺データを完全に削除する", type="primary", use_container_width=True):
                    st.session_state.delete_target = {
                        "idx": st.session_state.selected_idx,
                        "event": st.session_state.selected_event,
                        "name": row_data["氏名"]
                    }
                    st.rerun()

    except Exception as e:
        st.error(f"詳細データの読み込み中にエラーが発生しました: {e}")
        if st.button("一覧に戻る"):
            st.session_state.view_mode = "list"
            st.session_state.selected_idx = None
            st.session_state.selected_event = None
            st.rerun()
