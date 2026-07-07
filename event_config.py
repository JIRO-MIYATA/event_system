import os
import time
import uuid
import shutil
import pandas as pd

# デフォルトのメールテンプレート定義（重複排除）
DEFAULT_MAIL_TEMPLATES = {
    "kansha": {
        "subject": "【ご案内】当日の受付用QRコードについて",
        "body": "{name} 様\n\nお世話になっております。イベント事務局です。\n\n当日の受付用のQRコードをお送りいたします。\n添付されているQRコード画像（{c_id}_{name}.png）を受付カメラにかざしてご入場ください。\n\nよろしくお願い申し上げます。"
    },
    "golf": {
        "subject": "【ご案内】当日の受付用QRコードについて",
        "body": "{name} 様\n\nお世話になっております。イベント事務局です。\n\n当日の受付用のQRコードをお送りいたします。\n添付されているQRコード画像（{c_id}_{name}.png）を受付カメラにかざしてご入場ください。\n\nよろしくお願い申し上げます。"
    }
}

def resolve_column_names(df, event_key=""):
    """
    データフレームから共通の操作に必要なカラム名を解決して返す。
    """
    col_map = {str(c).strip(): c for c in df.columns}
    
    id_col = col_map.get("ID", "ID")
    name_col = col_map.get("氏名", col_map.get("Name", "氏名"))
    email_col = col_map.get("メールアドレス", col_map.get("Email", "メールアドレス"))
    
    if event_key == "golf":
        seat_col = col_map.get("コース", col_map.get("座席", col_map.get("Seat", "コース")))
    else:
        seat_col = col_map.get("座席", col_map.get("コース", col_map.get("Seat", "座席")))
        
    company_col = col_map.get("会社名", col_map.get("Company", "会社名"))
    attend_col = col_map.get("出欠", col_map.get("Attendance", "出欠"))
    status_col = col_map.get("ステータス", col_map.get("Status", "ステータス"))
    
    return {
        "id_col": id_col,
        "name_col": name_col,
        "email_col": email_col,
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
