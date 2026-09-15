import os
import time
import uuid
import shutil
import pandas as pd

# デフォルトのメールテンプレート定義（重複排除）
DEFAULT_MAIL_TEMPLATES = {
    "kansha": {
        "subject": "感謝の集い/受付用QRコードのご案内",
        "body": "平素は格別のご高配を賜り、誠にありがとうございます。\n朝日電器株式会社 感謝の集い事務局です。\nこのたびは、弊社「感謝の集い」へご出席いただき、誠にありがとうございます。\n\n当日の受付に必要となる入場用QRコードをお送りいたしますので、ご来場前にご確認くださいますようお願いいたします。\n\n【入場用QRコード】\n{company}\n{name} 様\n\n（{c_id}_{name}.png）\n\nよろしくお願い申し上げます。"
    },
    "golf": {
        "subject": "懇親ゴルフ会/当日の組合せ表・請求書のご案内",
        "body": "{name} 様\n\nお世話になっております。\n朝日電器株式会社でございます。\n\nこの度は、懇親ゴルフへご参加のお申込みをいただき、誠にありがとうございます。\n当日の受付窓口にて、貴社名とお名前をお申し出くださいますようお願い申し上げます。\n（QRコードのご提示は不要です）\n\nそれでは、当日お会いできますことを心より楽しみにしております。\n\nよろしくお願い申し上げます。"
    }
}

def is_valid_participant(row, name_col="氏名", company_col="会社名"):
    """
    行データが有効な参加者かどうかを判定する。
    氏名または会社名が空欄、nan、あるいは凡例行などの場合はFalseを返す。
    """
    name = str(row.get(name_col, "")).strip() if pd.notna(row.get(name_col)) else ""
    company = str(row.get(company_col, "")).strip() if pd.notna(row.get(company_col)) else ""
    
    if not name or name.lower() == "nan" or not company or company.lower() == "nan":
        return False
    if "凡例" in name or "凡例" in company:
        return False
    return True

def resolve_column_names(df, event_key=""):
    """
    データフレームから共通の操作に必要なカラム名を解決して返す。
    存在しないカラムはNoneを返す。
    """
    col_map = {str(c).strip(): c for c in df.columns}
    
    id_col = col_map.get("ID", "ID")
    name_col = col_map.get("氏名", col_map.get("Name", "氏名"))
    email_col = col_map.get("メールアドレス", col_map.get("Email", "メールアドレス"))
    cc_col = col_map.get("CCメールアドレス", col_map.get("CCEmail", "CCメールアドレス"))
    company_kana_col = col_map.get("会社名（ふりがな）", "会社名（ふりがな）")
    
    # ゴルフの場合はコース列不要（存在しない場合はNone）
    if event_key == "golf":
        seat_col = col_map.get("コース", col_map.get("テーブル", col_map.get("座席", col_map.get("Seat", None))))
    else:
        seat_col = col_map.get("テーブル", col_map.get("座席", col_map.get("コース", col_map.get("Seat", None))))
        
    company_col = col_map.get("会社名", col_map.get("Company", "会社名"))
    attend_col = col_map.get("出欠", col_map.get("Attendance", "出欠"))
    status_col = col_map.get("ステータス", col_map.get("Status", "ステータス"))
    
    return {
        "id_col": id_col,
        "name_col": name_col,
        "email_col": email_col,
        "cc_col": cc_col,
        "company_kana_col": company_kana_col,
        "seat_col": seat_col,
        "company_col": company_col,
        "attend_col": attend_col,
        "status_col": status_col
    }

def safe_read_excel(filepath, max_retries=3):
    """
    一時ファイル（UUID付き）を経由して安全にExcelを読み込む。
    競合時や0バイトコピー時はmax_retries回リトライする。
    """
    if not os.path.exists(filepath):
        return pd.DataFrame()
        
    last_error = None
    for attempt in range(max_retries):
        temp_file = f"temp_read_{uuid.uuid4().hex}_{os.path.basename(filepath)}"
        try:
            shutil.copy2(filepath, temp_file)
            # サイズチェック
            if os.path.exists(temp_file) and os.path.getsize(temp_file) > 0:
                df = pd.read_excel(temp_file)
                try:
                    os.remove(temp_file)
                except Exception:
                    pass
                return df
        except Exception as e:
            last_error = e
            try:
                if os.path.exists(temp_file):
                    os.remove(temp_file)
            except Exception:
                pass
            time.sleep(0.5)
            
    # リトライ失敗時のフォールバック
    try:
        return pd.read_excel(filepath)
    except Exception as e:
        raise Exception(f"Excelファイルの安全な読み込みに失敗しました: {last_error or e}")

def safe_update_excel_by_id(filepath, id_col, target_id, updates_dict, max_retries=3):
    """
    指定したIDを持つ行に対し、updates_dictの内容で更新を行い保存する。
    最新のExcelを再読み込みしてから更新することで上書き競合を防ぐ（アトミックな更新の疑似実現）。
    """
    for attempt in range(max_retries):
        try:
            # 最新状態を読み込み
            df = safe_read_excel(filepath, max_retries=1)
            if df.empty or id_col not in df.columns:
                return False
                
            # 対象IDを検索
            mask = df[id_col].astype(str) == str(target_id)
            if not mask.any():
                return False
                
            # 値を更新
            for col, val in updates_dict.items():
                if col not in df.columns:
                    df[col] = val # カラムがない場合は追加
                df.loc[mask, col] = val
                
            # 保存（ここでPermissionErrorが発生する可能性がある）
            df.to_excel(filepath, index=False)
            return True
        except PermissionError:
            time.sleep(0.5)
        except Exception:
            time.sleep(0.5)
            
    raise Exception(f"Excelファイルへの書き込み競合が発生し、{max_retries}回のリトライに失敗しました。")


import re
from datetime import date

def get_bulk_confirm_counts(filepath, event_key=""):
    """
    ステータス未設定（空白）の行のうち、有効な対象行数とスキップ対象行数を取得する。
    Returns: (valid_count, skipped_count)
    """
    df = safe_read_excel(filepath)
    if df.empty:
        return 0, 0
    cols = resolve_column_names(df, event_key)
    name_col = cols["name_col"]
    company_col = cols["company_col"]
    status_col = cols["status_col"]
    
    status_series = df[status_col].fillna("").astype(str).str.strip() if status_col in df.columns else pd.Series([""] * len(df))
    blank_indices = df[status_series == ""].index
    
    valid_count = 0
    skipped_count = 0
    for idx in blank_indices:
        if is_valid_participant(df.loc[idx], name_col, company_col):
            valid_count += 1
        else:
            skipped_count += 1
    return valid_count, skipped_count

def bulk_confirm_blank_status(filepath, event_key=""):
    """
    ステータスが未設定（空白）の行のうち、氏名および会社名が有効に入力されている行のみを対象に、
    「登録日時」を当日日付、「ステータス」を「確定」に一括更新する。
    氏名または会社名が空欄（凡例行等を含む）の行は対象外としてスキップする。

    Parameters
    ----------
    filepath : str
        対象のExcelファイルパス
    event_key : str
        イベント識別子 ("kansha" または "golf")

    Returns
    -------
    tuple of (int, int)
        (更新した件数, スキップした件数)
    """
    df = safe_read_excel(filepath)
    if df.empty:
        return 0, 0

    cols = resolve_column_names(df, event_key)
    name_col = cols["name_col"]
    company_col = cols["company_col"]
    status_col = cols["status_col"]

    today_str = date.today().strftime("%Y/%m/%d")

    status_series = df[status_col].fillna("").astype(str).str.strip() if status_col in df.columns else pd.Series([""] * len(df))
    blank_indices = df[status_series == ""].index

    if len(blank_indices) == 0:
        return 0, 0

    # 登録日時とステータス列の確保
    if "登録日時" not in df.columns:
        df["登録日時"] = ""
    if "ステータス" not in df.columns:
        df["ステータス"] = ""

    valid_indices = []
    skipped_count = 0
    for idx in blank_indices:
        if is_valid_participant(df.loc[idx], name_col, company_col):
            valid_indices.append(idx)
        else:
            skipped_count += 1

    if valid_indices:
        df.loc[valid_indices, "登録日時"] = today_str
        df.loc[valid_indices, "ステータス"] = "確定"
        df.to_excel(filepath, index=False)

    return len(valid_indices), skipped_count

def clean_company_name(name):
    if not name or pd.isna(name):
        return ""
    name = str(name).strip().replace(" ", "").replace("　", "")
    # 法人格表記の除去 (株式会社、(株)、有限会社、(有)、合同会社等、および全角半角の括弧)
    name = re.sub(r'\(株\)|（株）|\(有\)|（有）|\(合\)|（合）|株式会社|有限会社|合同会社', '', name)
    return name

def clean_person_name(name):
    if not name or pd.isna(name):
        return ""
    return str(name).strip().replace(" ", "").replace("　", "")

# キャッシュ用変数
_furigana_db = None

def load_reference_furigana():
    global _furigana_db
    if _furigana_db is not None:
        return _furigana_db
        
    ref_file = "58期 参考ふりがな.xlsx"
    company_map = {}
    person_map = {}
    
    if os.path.exists(ref_file):
        try:
            df = pd.read_excel(ref_file)
            # カラム存在チェック
            if "会社名" in df.columns and "会社名フリガナ" in df.columns:
                for _, row in df.iterrows():
                    c_name = row["会社名"]
                    c_kana = row["会社名フリガナ"]
                    if pd.notna(c_name) and pd.notna(c_kana):
                        key = clean_company_name(c_name)
                        if key:
                            company_map[key] = str(c_kana).strip()
                            
            if "氏名" in df.columns and "ふりがな" in df.columns:
                for _, row in df.iterrows():
                    p_name = row["氏名"]
                    p_kana = row["ふりがな"]
                    if pd.notna(p_name) and pd.notna(p_kana):
                        key = clean_person_name(p_name)
                        if key:
                            person_map[key] = str(p_kana).strip()
        except Exception as e:
            print(f"警告: 58期 参考ふりがな.xlsx の読み込み中にエラーが発生しました: {e}")
            
    _furigana_db = (company_map, person_map)
    return _furigana_db

def lookup_reference_furigana(company_name, person_name):
    """
    会社名、氏名から58期データを参考にふりがなを検索して返す。
    見つからない場合はNoneを返す。
    """
    company_map, person_map = load_reference_furigana()
    
    c_kana = None
    p_kana = None
    
    if company_name:
        c_key = clean_company_name(company_name)
        c_kana = company_map.get(c_key)
        
    if person_name:
        p_key = clean_person_name(person_name)
        p_kana = person_map.get(p_key)
        
    return c_kana, p_kana
